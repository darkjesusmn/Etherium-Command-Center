$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Owner-thread transition metadata. Keys/signatures are compared in memory only;
# the native reviewed decision allowlist controls what may enter Program Log.
function New-EccActivityDebugState {
    param([hashtable]$SharedState)
    return @{Shared=$SharedState;Manager=$null;Trace=$null;States=@{};Pending=[Collections.Generic.List[object]]::new();PendingKeys=@{};Suppressed=0L}
}
function Write-EccActivityDebug {
    param($State,[string]$Key,[string]$Signature,[string]$Event,[long]$Count=1)
    try{
        if(-not $State){return}
        $manager=$State.Shared.EccOperations.Manager
        if(-not $manager){
            $settings=$State.Shared.Settings
            $enabled=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
            if(-not $enabled){$State.States.Clear();$State.Pending.Clear();$State.PendingKeys.Clear();$State.Suppressed=0;$State.Trace=$null;return}
            if($State.PendingKeys.ContainsKey($Key) -and $State.PendingKeys[$Key] -ceq $Signature){return}
            if(-not $State.PendingKeys.ContainsKey($Key) -and $State.PendingKeys.Count -ge 32){$State.Suppressed++;return}
            $State.PendingKeys[$Key]=$Signature
            if($State.Pending.Count -lt 32){$State.Pending.Add(@{Key=$Key;Signature=$Signature;Event=$Event;Count=$Count})}else{$State.Suppressed++}
            return
        }
        if(-not $manager.DebugEnabled){$State.States.Clear();$State.Pending.Clear();$State.PendingKeys.Clear();$State.Suppressed=0;$State.Trace=$null;return}
        if(-not [object]::ReferenceEquals($manager,$State.Manager)){$State.Manager=$manager;$State.Trace=$null;$State.States.Clear()}
        if(-not $State.Trace){$State.Trace=$manager.CreateCommandTrace()}
        if($State.Trace -and $State.Pending.Count){
            [void]$State.Trace.TraceDecision('activity-debug-deferred',$State.Pending.Count)
            foreach($record in $State.Pending){[void]$State.Trace.TraceDecision($record.Event,$record.Count);$State.States[$record.Key]=$record.Signature}
            $State.Pending.Clear();$State.PendingKeys.Clear()
        }
        if($State.Trace -and $State.Suppressed){[void]$State.Trace.TraceDecision('activity-debug-deferred-suppressed',$State.Suppressed);$State.Suppressed=0}
        if($State.States.ContainsKey($Key) -and $State.States[$Key] -ceq $Signature){return}
        if($State.Trace){[void]$State.Trace.TraceDecision($Event,$Count);$State.States[$Key]=$Signature}
    }catch{} # Diagnostics cannot change worker results or ownership.
}
function Write-EccOperationDebugDecision {
    param($Operation,[string]$Event,[long]$Count=1)
    try{if($Operation){[void]$Operation.TraceDecision($Event,$Count)}}catch{}
}
function Write-EccInstallerExitDebug {
    param($Operation,[Nullable[int]]$ExitCode)
    try{if($Operation){[void]$Operation.TraceInstallerExit($ExitCode)}}catch{} # Optional reporting cannot change install/handle ownership.
}
Export-ModuleMember -Function New-EccActivityDebugState,Write-EccActivityDebug,Write-EccOperationDebugDecision,Write-EccInstallerExitDebug

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ActivityDebug' $script:eccImportClock $false}
