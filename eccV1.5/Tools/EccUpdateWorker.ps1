#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Root,
    [Parameter(Mandatory)][ValidateRange(0,2147483647)][int]$HostPid,
    [Parameter(Mandatory)][ValidateSet('Apply','Recover','Rollback')][string]$Action,
    [Parameter(Mandatory)][ValidatePattern('^[a-f0-9]{32}$')][string]$Token,
    [string]$Version='', [string]$PreviousVersion='', [ValidateSet('Stable','Beta')][string]$Channel
)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\EccUpdateTransaction.ps1"
$timer=[Diagnostics.Stopwatch]::StartNew()
$request=if($env:ECC_UPDATE_REQUEST -cmatch '\A[a-f0-9]{32}\z' -and $env:ECC_UPDATE_REQUEST -ne $Token){$env:ECC_UPDATE_REQUEST}else{[guid]::NewGuid().ToString('N')}
$script:workerStage='admission'
$script:workerDrops=0
$script:workerWaitMs=0
$script:healthReason=''
$script:lastConfirmed='request-received'
# A refusal before lock ownership must never write the installation ledger.
try{
$pattern='\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z'
if ($Token -cnotmatch '\A[a-f0-9]{32}\z' -or $Version.Length -gt 64 -or $PreviousVersion.Length -gt 64 -or
    (($Version -or $Action -ne 'Recover') -and $Version -cnotmatch $pattern) -or
    ($Action -eq 'Apply' -and ($PreviousVersion -cnotmatch $pattern -or !$Channel -or
      ($Version.Contains('-') -ne ($Channel -eq 'Beta'))))){throw 'Invalid update request.'}
$Root=$Root.TrimEnd('\')
if ($Root -notmatch '^[a-z]:\\.' -or [IO.Path]::GetFullPath($Root) -ne $Root -or
    ($PSScriptRoot -ne "$Root\Tools" -and $PSScriptRoot -ne "$Root\Requirements\Updates\worker-$Token") -or
    [IO.DriveInfo]::new($Root.Substring(0,3)).DriveType -ne 'Fixed'){
    throw 'Run only from the local packaged installation.'
}
$store="$Root\Backups\EccUpdates"
$session="$Root\Requirements\Updates\$Token"
$launcher="$Root\Start ECC Preview.exe"
$history="$store\History.jsonl"
$hostLock="$store\Host.lock"
foreach($path in $launcher,$history,$hostLock,"$store\Handoff.lock",$session,$PSScriptRoot){
    Assert-EccBackupPath $path
}
foreach($name in '.git','ECC-Signing','ECC-Git','Desktop\Host\Ecc.Desktop.csproj'){
    if(Test-Path -LiteralPath "$Root\$name"){throw 'Developer installations cannot be updated.'}
}
if (![IO.File]::Exists($launcher) -or (Test-Path -LiteralPath $session)){throw 'Invalid installation or reused session.'}
[void][IO.Directory]::CreateDirectory($store)
$handoff=[IO.File]::Open("$store\Handoff.lock",'OpenOrCreate','ReadWrite','None')
}catch{
    $cause=$_.Exception.GetBaseException()
    $reason=if($cause -is [UnauthorizedAccessException]){'access-denied'}elseif(($cause.HResult -band 65535) -eq 32){'handoff-busy'}else{'installation-or-request-invalid'}
    Write-Verbose "[DEBUG] EccUpdateWorker.ps1 request=$request action=$Action stage=admission attempt=1"
    Write-Verbose "[CONTEXT] request=$request refused before any package change."
    Write-Verbose "[ERROR] request=$request reason=$reason. Check for another updater, then verify the local packaged installation and write permissions."
    Write-Verbose "[PERF] request=$request totalMs=$($timer.ElapsedMilliseconds) retries=0 skipped=0 drops=0"
    throw
}

function Write-WorkerEvent([string]$Level,[string]$Outcome,[string]$Message){
    try{
    Write-Verbose "[$Level] request=$request stage=$script:workerStage $Message"
    $event=[ordered]@{timestamp=[DateTime]::UtcNow.ToString('o');actor='Worker';version=$Version
        # A backup callback has its own Action. Keep the original handoff action in every ledger row.
        message=$Message;outcome=$Outcome;elapsedMs=$timer.ElapsedMilliseconds;level=$Level;action=$script:Action
        request=$request;source='EccUpdateWorker.ps1';stage=$script:workerStage;attempt=1;lastConfirmed=$script:lastConfirmed
        queueMs=$script:workerWaitMs;executionMs=($timer.ElapsedMilliseconds-$script:workerWaitMs);drops=$script:workerDrops;retries=0;skipped=0}
    $line=($event | ConvertTo-Json -Compress)+[Environment]::NewLine
    Assert-EccBackupPath $history
    $tmp="$store\$([IO.Path]::GetRandomFileName())"
    $outputStream=[IO.File]::Open($tmp,'CreateNew','Write','None')
    try{
        if([IO.File]::Exists($history)){
            $inputStream=[IO.File]::OpenRead($history)
            try{$inputStream.CopyTo($outputStream)}finally{$inputStream.Dispose()}
        }
        $data=[Text.Encoding]::UTF8.GetBytes($line)
        $outputStream.Write($data,0,$data.Length)
        $outputStream.Flush($true)
    }finally{$outputStream.Dispose()}
    if([IO.File]::Exists($history)){[IO.File]::Replace($tmp,$history,[NullString]::Value)}
    else{[IO.File]::Move($tmp,$history)}
    }catch{
        # Diagnostic storage must not abort a transaction or suppress a restart.
        $script:workerDrops++
        [Console]::Error.WriteLine('Update history unavailable. Check Backups\EccUpdates permissions after the operation.')
    }
}

function Send-EccProgress([string]$Stage,[int]$Percent,[string]$Message,[string]$FileName='',[string]$Detail='',[switch]$Done,[switch]$Failed){
    # Status is advisory. A closed or slow viewer must never interrupt recovery.
    try {
        if(!$Done -and $Stage -ne $script:workerStage -and $Stage -in @('Preparing ECC','Checking installation','Verifying update','Installing update','Restarting ECC','Preparing rollback','Preparing backup','Verifying backup','Checking rollback','Checking write access','Testing backup restore','Checking restored files')){
            $script:workerStage=$Stage
            Write-WorkerEvent DEBUG Checking "Entered $Stage."
        }
        $statusPath="$session\Progress.json"
        $tmp="$session\$([IO.Path]::GetRandomFileName())"
        $data=[ordered]@{stage=$Stage;percent=$Percent;message=$Message;file=$FileName;detail=$Detail
            workerPid=$PID;request=$request;done=[bool]$Done;error=[bool]$Failed}
        [IO.File]::WriteAllText($tmp,($data|ConvertTo-Json -Compress))
        if([IO.File]::Exists($statusPath)){[IO.File]::Replace($tmp,$statusPath,[NullString]::Value)}
        else{[IO.File]::Move($tmp,$statusPath)}
    } catch {
        if(!$script:progressWarning){
            $script:progressWarning=$true
            try{Write-WorkerEvent ERROR Display 'Progress display unavailable. The update continues.'}catch{}
        }
    }
}
function Start-EccProgressWindow {
    $viewer="$PSScriptRoot\EccUpdateWindow.ps1"
    if(![IO.File]::Exists($viewer)){return}
    try{
        Assert-EccBackupPath $viewer
        $info=[Diagnostics.ProcessStartInfo]::new("$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe")
        $info.UseShellExecute=$false
        $info.CreateNoWindow=$true
        $info.EnvironmentVariables['ECC_UPDATE_REQUEST']=$request
        $info.Arguments='-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -File "'+$viewer+'" -Root "'+$Root+'" -Token '+$Token
        [Diagnostics.Process]::Start($info).Dispose()
    }catch{try{Write-WorkerEvent ERROR Display 'Patch could not open the progress window. The update continues.'}catch{}}
}
function Open-HostLease([int]$Seconds){
    $wait=[Diagnostics.Stopwatch]::StartNew()
    do {
        Assert-EccBackupPath $hostLock
        try{return [IO.File]::Open($hostLock,'OpenOrCreate','ReadWrite','None')}
        catch [IO.IOException]{Start-Sleep -Milliseconds 200}
    }while($wait.Elapsed.TotalSeconds -lt $Seconds)
    throw 'ECC is still running. Recovery must wait for shutdown.'
}
function Start-WorkerDesktop([string]$SessionToken){
    Assert-EccBackupPath $launcher
    $start=[Diagnostics.ProcessStartInfo]::new($launcher)
    $start.WorkingDirectory=$Root
    $start.UseShellExecute=$false
    $start.EnvironmentVariables['ECC_UPDATE_REQUEST']=$request
    $start.EnvironmentVariables.Remove('ECC_UPDATE_TOKEN')
    if ($SessionToken){$start.EnvironmentVariables['ECC_UPDATE_TOKEN']=$SessionToken}
    [Diagnostics.Process]::Start($start).Dispose()
}
function New-WorkerSignal([string]$Name){
    Assert-EccBackupPath "$session\$Name"
    [IO.File]::Open("$session\$Name",'CreateNew','Write','None').Dispose()
}
function Test-WorkerHealth([string]$Snapshot){
    $script:lease.Dispose()
    $script:lease=$null
    Start-WorkerDesktop $Token
    $wait=[Diagnostics.Stopwatch]::StartNew()
    while($wait.Elapsed.TotalSeconds -lt 60){
        Start-Sleep -Milliseconds 250
        $signal="$session\Healthy.txt"
        Assert-EccBackupPath $signal
        if(![IO.File]::Exists($signal)){continue}
        Assert-EccBackupPath "$session\HostPid.txt"
        if(([IO.FileInfo]$signal).Length -gt 128 -or [IO.File]::ReadAllText($signal) -cne $Version){$script:healthReason='health-version-mismatch';return $false}
        $child=[int][IO.File]::ReadAllText("$session\HostPid.txt")
        Assert-EccUserData $Root $Snapshot
        Assert-EccBackupPath $hostLock
        try{
            [IO.File]::Open($hostLock,'Open','ReadWrite','None').Dispose()
            $script:healthReason='host-lock-released'
            return $false
        } catch [IO.IOException] {
            if(($_.Exception.HResult -band 65535) -ne 32){throw}
        }
        $running=($child -gt 0 -and $null -ne (Get-Process -Id $child -ErrorAction SilentlyContinue))
        if(!$running){$script:healthReason='host-exited'}
        return $running
    }
    $script:healthReason='health-timeout-60s'
    return $false
}
$script:lease=$null
$restart=$false
$outcome='Failed'
try{
    [void][IO.Directory]::CreateDirectory($session)
    Send-EccProgress 'Preparing ECC' 2 'Waiting for the desktop to close safely.'
    Start-EccProgressWindow
    $script:EccProgressCallback={
        param($step,$percent,$note,$fileName,$detail)
        Send-EccProgress $step $percent $note $fileName $detail
    }
    New-WorkerSignal 'Armed.txt'
    $script:lastConfirmed='handoff-armed'
    Write-WorkerEvent DEBUG Started 'Offline handoff acquired.'
    Write-WorkerEvent CONTEXT Started "Requested $Action. Waiting for exclusive access before changing application files."
    $waitStart=$timer.ElapsedMilliseconds
    try{
    if($HostPid){
        $old=Get-Process -Id $HostPid -ErrorAction SilentlyContinue
        if($old -and !$old.WaitForExit(90000)){throw 'Previous ECC host is still running.'}
    }
    $script:lease=Open-HostLease 5
    }finally{$script:workerWaitMs=$timer.ElapsedMilliseconds-$waitStart}
    $script:lastConfirmed='desktop-closed'
    Send-EccProgress 'Checking installation' 5 'Checking the portable folder before making changes.'
    Get-EccBackupTree $Root -Installed -CheckOnly | Out-Null
    Write-WorkerEvent CONTEXT Offline 'Desktop closed and portable installation checked.'
    if($Action -eq 'Apply'){
        if(Test-Path -LiteralPath "$store\Pending.txt"){throw 'Interrupted update needs recovery.'}
        foreach($ext in 'zip','json','json.sig'){
            Assert-EccBackupPath "$Root\Requirements\Updates\$Version\ECC-$Version-win-x64.$ext"
        }
        . "$Root\Modules\PortableRequirements.ps1"
        Send-EccProgress 'Verifying update' 9 'Checking the runtime and signed package.' "ECC-$Version-win-x64.zip"
        $runtime=Initialize-EccPortableRequirements -Root $Root -Offline
        Assert-EccBackupPath $runtime.DotNet
        $dll="$Root\Desktop\Host\bin\Portable\Ecc.Desktop.dll"
        & $runtime.DotNet $dll --extract-update $Version $Channel $Token | Out-Null
        if($LASTEXITCODE -ne 0){throw 'Installed verifier rejected the package.'}
        $files="$session\Files"
        Assert-EccBackupPath $files
        $inventory=@(Get-EccApplicationPaths $Root)
        $payload=@(Get-EccBackupTree $files | Where-Object {!$_.StartsWith('D ')})
        if (!$payload.Count -or (Compare-Object $inventory @($payload | ForEach-Object {$_.Substring(65)}) -CaseSensitive)){
            throw 'Unexpected extracted application inventory.'
        }
        [long]$bytes=0
        foreach($row in $payload){
            $relative=$row.Substring(65)
            if($relative -ne 'Modules\PerformanceCounterReader.cs' -and ![IO.File]::Exists("$Root\$relative")){
                throw 'Installed application is incomplete.'
            }
            $bytes+=([IO.FileInfo]"$files\$relative").Length
        }
        Write-WorkerEvent CONTEXT Verified 'Package verified by the installed desktop.'
        $script:lastConfirmed='package-verified'
        $script:workerStage='backup'
        $beforeRestore={
            if(!$script:lease){
                New-WorkerSignal 'Rejected.txt'
                $script:lease=Open-HostLease 40
            }
        }
        try{
            Send-EccProgress 'Checking write access' 14 'Checking storage and permissions before backing up ECC.'
            Invoke-EccOfflineTransaction -Root $Root -ParentRequest $request -RequiredBytes $bytes -PreviousVersion $PreviousVersion -VerifiedTargets $inventory -ApplyVerified {
                $script:lastConfirmed='restore-verified'
                Send-EccProgress 'Installing update' 70 'Backup restored and verified in temporary storage. Installing application files.'
                Copy-EccBackupTree $payload $files $Root -Restore
            } -ConfirmHealth {
                param($snapshot)
                Send-EccProgress 'Restarting ECC' 94 'Waiting for the updated desktop to pass startup checks.'
                Test-WorkerHealth $snapshot
            } -BeforeRestore $beforeRestore
        }catch{
            if($_.Exception.Message -eq 'Update rejected. Previous files restored.'){
                $restart=$true
                $outcome='Restored'
                $script:lastConfirmed='previous-files-restored'
            }
            throw
        }
        New-WorkerSignal 'Accepted.txt'
        $outcome='Committed'
    }else{
        if($Action -eq 'Recover'){
            if(![IO.File]::Exists("$store\Pending.txt")){throw 'No pending update.'}
            Invoke-EccOfflineTransaction -Root $Root -ParentRequest $request -Recover
        }else{
            Invoke-EccOfflineTransaction -Root $Root -ParentRequest $request -Rollback -ExpectedVersion $Version
        }
        $outcome='Restored'
        $restart=$true
    }
    $script:lastConfirmed=$outcome
    Write-WorkerEvent CONTEXT $outcome 'Offline operation completed.'
    if($restart){Send-EccProgress 'Restored' 100 'Previous files restored. Reopening ECC.' -Done}
    else{Send-EccProgress 'Update complete' 100 "ECC $Version passed startup checks." -Done}
}catch{
    $cause=$_.Exception.GetBaseException()
    $message=if($outcome -eq 'Restored'){"Update rejected and previous files restored. $script:healthReason Check the previous version opens before another update."}
        elseif($_.Exception.Message -eq 'Invalid recovery record.'){'Pending.txt has invalid metadata. Keep ECC closed and compare the record with a known good backup.'}
        elseif($_.Exception.Message -eq 'Backup inventory changed.' -or $_.Exception.Message -like 'Portable backup * reason=inventory-mismatch'){'Snapshot verification failed. Keep ECC closed and compare Manifest.txt with a known good backup.'}
        elseif([IO.File]::Exists("$store\Pending.txt")){'Update interrupted. Close ECC and run Tools\Recover-EccUpdate.ps1.'}
        elseif($script:workerStage -in 'Testing backup restore','Checking restored files'){'The temporary restore failed verification. No application files changed. Check available space, the backup manifest and folder permissions before retrying.'}
        elseif($cause -is [UnauthorizedAccessException]){'Access denied. Check Properties > Security for Modify access to the portable ECC folder.'}
        elseif(($cause.HResult -band 65535) -eq 32){'A file is locked. Close other ECC windows and programs using this folder before retrying.'}
        else{switch -Exact ($_.Exception.Message){
            'Installed verifier rejected the package.' {"Package verification failed (exit $LASTEXITCODE). Download the matching signed release again."}
            'Insufficient space for backup and update.' {'Free space on the ECC drive for the update, a complete backup and a temporary restore copy before retrying.'}
            'Update target is read-only.' {'ECC cannot replace a read-only application file. Check the installation folder attributes and Modify permissions before retrying.'}
            'Installed application is incomplete.' {'A required ECC application file is missing. Repair the installation from a verified full package before updating.'}
            'No pending update.' {'No pending recovery record. Open ECC and review update history.'}
            'Rollback selection changed.' {'Rollback version changed. Reopen update history and verify the previous version before selecting Rollback.'}
            'Previous ECC host is still running.' {$outcome='TimedOut';'Desktop did not exit within 90 seconds. Close ECC and confirm exit in Task Manager.'}
            'ECC is still running. Recovery must wait for shutdown.' {$outcome='TimedOut';'Host lock timed out. Close ECC and confirm exit in Task Manager.'}
            default {"Stopped during $script:workerStage. Last confirmed $script:lastConfirmed. Check update history and folder access before retrying."}
        }}
    Send-EccProgress 'Update stopped' 0 $message -Done -Failed
    Write-WorkerEvent ERROR $outcome $message
    Write-WorkerEvent CONTEXT $outcome "Last confirmed $script:lastConfirmed. No automatic update retry."
    throw
}finally{
    try{Write-WorkerEvent PERF $outcome 'Offline operation elapsed time.'}
    finally{
        if($script:lease){$script:lease.Dispose()}
        $handoff.Dispose()
        if($restart){Start-WorkerDesktop ''}
    }
}
