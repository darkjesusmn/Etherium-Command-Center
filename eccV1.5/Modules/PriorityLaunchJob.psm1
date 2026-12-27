$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
if(-not ('Ecc.PriorityLaunchJob' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot PriorityLaunchJob.cs) -ErrorAction Stop}
if(-not ('Ecc.PriorityLaunchFailureException' -as [type])){throw 'Native launch types changed; close and restart ECC before loading the updated launch module.'}
function Get-EccPriorityLaunchFailure {
    param($Failure)
    $error=$Failure.Exception
    for($depth=0;$error -and $depth -lt 12;$depth++){
        if($error -is [Ecc.PriorityLaunchFailureException]){return @{Receipt=$error.Rollback;Owner=$error.GetRetainedOwner();OriginalFailure=$error.InnerException}}
        $error=$error.InnerException
    }
    return $null
}
function Assert-EccNoFailedPriorityLaunch {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source)
    if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$Prefix.ToUpperInvariant()+':'+$Source]){throw 'A failed suspended launch still has retained ownership; stop/release that exact owner before another launch.'}
}
function Publish-EccLaunchRollback {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source,$Receipt)
    try{
        if(-not $Receipt){return}
        $row=@{id=[string]$Receipt.Id;ownerId=[string]$Receipt.OwnerId;role=$Source.ToLowerInvariant();jobStop=[string]$Receipt.JobStop;processStop=[string]$Receipt.ProcessStop;wait=[string]$Receipt.Wait;release=[string]$Receipt.Release;setupRelease=[string]$Receipt.SetupRelease;
            processCreated=[bool]$Receipt.ProcessCreated;exitObserved=[bool]$Receipt.ExitObserved;exitObservedUtc=$(if($Receipt.ExitObservedUtc){([datetime]$Receipt.ExitObservedUtc).ToUniversalTime().ToString('o')}else{$null});ownerRetained=[bool]$Receipt.OwnerRetained;cleanupFailures=[long]$Receipt.CleanupFailures;elapsedMs=[double]$Receipt.ElapsedMs;observedUtc=$Receipt.ObservedUtc.ToUniversalTime().ToString('o');kernelReleaseVerified=$false}
        if($SharedState -and [Threading.Monitor]::TryEnter($SharedState.SyncRoot)){
            try{if(-not $SharedState.LaunchRollbackHealth){$SharedState.LaunchRollbackHealth=@{}};$SharedState.LaunchRollbackHealth[$Prefix.ToUpperInvariant()+':'+$Source]=$row.Clone()}
            finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        }
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::LaunchRollbackOutcome($row)}}catch{}
    }catch{} # No replay, original error replacement, or raw exception formatting.
}
function Register-EccFailedPriorityLaunch {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source,$Owner,$Receipt,$Process,$Stdin)
    if(-not $Receipt){return}
    $key=$Prefix.ToUpperInvariant()+':'+$Source
    if($Receipt.OwnerRetained){
        if(-not $Owner){throw 'Failed launch owner is unavailable; cleanup remains unconfirmed.'}
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if(-not $SharedState.FailedPriorityLaunches){$SharedState.FailedPriorityLaunches=[hashtable]::Synchronized(@{})}
            $prior=$SharedState.FailedPriorityLaunches[$key]
            if($prior -and -not [object]::ReferenceEquals($prior.Owner,$Owner)){throw 'Another failed launch owner is already retained; replacement refused.'}
            $SharedState.FailedPriorityLaunches[$key]=@{Owner=$Owner;Process=$(if($Process){$Process}else{$Owner.RootProcess});Stdin=$(if($Stdin){$Stdin}else{$Owner.StandardInput});Receipt=$Receipt}
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    }else{
        Remove-EccReleasedLaunchBinding $SharedState $Prefix $Source $Owner $Process $Stdin
    }
    Publish-EccLaunchRollback $SharedState $Prefix $Source $Receipt
}
function Remove-EccReleasedLaunchBinding {
    param([hashtable]$SharedState,[string]$Prefix,[string]$Source,$Owner,$Process,$Stdin)
    $prefixKey=$Prefix.ToUpperInvariant();$key=$prefixKey+':'+$Source
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if($Owner -and $SharedState.PriorityLaunchJobs -and [object]::ReferenceEquals($SharedState.PriorityLaunchJobs[$key].Owner,$Owner)){$SharedState.PriorityLaunchJobs.Remove($key)}
        $table=if($Source -eq 'Fika'){$SharedState.FikaHeadlessManagers}else{$SharedState.RunningServers}
        if($Process -and $table -and [object]::ReferenceEquals($table[$prefixKey].Process,$Process)){$table.Remove($prefixKey)}
        if($Source -eq 'Server' -and $Stdin -and [object]::ReferenceEquals($SharedState.StdinHandles[$prefixKey],$Stdin)){$SharedState.StdinHandles.Remove($prefixKey)}
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Resolve-EccFailedPriorityLaunch {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source)
    $key=$Prefix.ToUpperInvariant()+':'+$Source;$binding=if($SharedState.FailedPriorityLaunches){$SharedState.FailedPriorityLaunches[$key]}else{$null}
    if(-not $binding){return}
    # Called only by an explicit stop path, never status/poll/start logging.
    # The native owner holds exact creation/process/job handles; no PID scan.
    $receipt=$binding.Owner.RollbackFailedLaunch();$binding.Receipt=$receipt
    Publish-EccLaunchRollback $SharedState $Prefix $Source $receipt
    if($receipt.OwnerRetained){throw 'Failed launch exit or cleanup is still unconfirmed; exact ownership retained.'}
    Remove-EccReleasedLaunchBinding $SharedState $Prefix $Source $binding.Owner $binding.Process $binding.Stdin
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{if([object]::ReferenceEquals($SharedState.FailedPriorityLaunches[$key],$binding)){$SharedState.FailedPriorityLaunches.Remove($key)}}finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Register-EccPriorityLaunchJob {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source,$Owner)
    $key=$Prefix.ToUpperInvariant()+':'+$Source
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        $root=$SharedState.PriorityLaunchRoots[$key]
        if(-not $root -or $root.Pid -ne $Owner.RootProcess.Id -or $root.StartedUtc -ne $Owner.RootStartedUtc){throw 'Native launch job does not match the registered launch identity.'}
        if(-not $SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs=[hashtable]::Synchronized(@{})}
        if($SharedState.PriorityLaunchJobs.ContainsKey($key)){throw 'Previous native launch ownership must be released before replacement.'}
        $SharedState.PriorityLaunchJobs[$key]=@{Generation=$root.Generation;Pid=$root.Pid;StartedUtc=$root.StartedUtc;Owner=$Owner}
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Stop-EccPriorityLaunchJob {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Server','Fika')][string]$Source)
    $key=$Prefix.ToUpperInvariant()+':'+$Source
    $binding=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key]}else{$null}
    if(-not $binding){return}
    $owner=$binding.Owner
    $owner.StopOwnedProcesses()
    $clock=[Diagnostics.Stopwatch]::StartNew()
    while(@($owner.Snapshot()).Count){if($clock.ElapsedMilliseconds -ge 5000){throw 'Owned native launch processes are still stopping; ownership retained.'};Start-Sleep -Milliseconds 20}
    $owner.Dispose()
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if([object]::ReferenceEquals($SharedState.PriorityLaunchJobs[$key],$binding)){$SharedState.PriorityLaunchJobs.Remove($key)}
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
Export-ModuleMember -Function Register-EccPriorityLaunchJob,Stop-EccPriorityLaunchJob,Get-EccPriorityLaunchFailure,Assert-EccNoFailedPriorityLaunch,Register-EccFailedPriorityLaunch,Resolve-EccFailedPriorityLaunch

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.PriorityLaunchJob' $script:eccImportClock $false}
