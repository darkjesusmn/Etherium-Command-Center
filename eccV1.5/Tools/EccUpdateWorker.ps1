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
Start-EccUpdateWork
$script:restartTimes=[ordered]@{}
$timer=[Diagnostics.Stopwatch]::StartNew()
$request=if($env:ECC_UPDATE_REQUEST -cmatch '\A[a-f0-9]{32}\z' -and $env:ECC_UPDATE_REQUEST -ne $Token){$env:ECC_UPDATE_REQUEST}else{[guid]::NewGuid().ToString('N')}
$script:workerStage='admission'
$script:workerDrops=0
$script:workerWaitMs=0
$script:progressRetries=0
$script:progressRetryMs=0
$script:healthReason=''
$script:healthLauncher=$null
$script:EccBackupRetries=0
$script:lastConfirmed='request-received'
# A refusal before lock ownership must never write the installation ledger.
try{
$pattern='\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z'
if ($Token -cnotmatch '\A[a-f0-9]{32}\z' -or $Version.Length -gt 64 -or $PreviousVersion.Length -gt 64 -or
    (($Version -or $Action -ne 'Recover') -and $Version -cnotmatch $pattern) -or
    ($Action -eq 'Apply' -and ($PreviousVersion -cnotmatch $pattern -or !$Channel -or
      ($Version.Contains('-') -ne ($Channel -eq 'Beta'))))){throw 'Invalid update request.'}
$Root=$Root.TrimEnd('\')
if ($Root -notmatch '^[a-z]:\\.' -or ![string]::Equals([IO.Path]::GetFullPath($Root),$Root,[StringComparison]::OrdinalIgnoreCase) -or
    (![string]::Equals($PSScriptRoot,"$Root\Tools",[StringComparison]::OrdinalIgnoreCase) -and
     ![string]::Equals($PSScriptRoot,"$Root\Requirements\Updates\worker-$Token",[StringComparison]::OrdinalIgnoreCase)) -or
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
Initialize-EccUpdateTemp $Root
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
    $reportLock=$null
    try{
    Write-Verbose "[$Level] request=$request stage=$script:workerStage $Message"
    # Relaunch and its terminal progress occur after releasing the handoff.
    # Skip the ledger write if another worker now owns the installation.
    if(!$handoff.CanRead){
        Assert-EccBackupPath "$store\Handoff.lock"
        $reportLock=[IO.File]::Open("$store\Handoff.lock",'Open','ReadWrite','None')
    }
    $event=[ordered]@{timestamp=[DateTime]::UtcNow.ToString('o');actor='Worker';version=$Version
        # A backup callback has its own Action. Keep the original handoff action in every ledger row.
        message=$Message;outcome=$Outcome;elapsedMs=$timer.ElapsedMilliseconds;level=$Level;action=$script:Action
        request=$request;source='EccUpdateWorker.ps1';stage=$script:workerStage;attempt=1;lastConfirmed=$script:lastConfirmed
        queueMs=$script:workerWaitMs;executionMs=($timer.ElapsedMilliseconds-$script:workerWaitMs);drops=$script:workerDrops;retries=($script:EccBackupRetries+$script:progressRetries);skipped=0
        progressRetries=$script:progressRetries;progressRetryMs=$script:progressRetryMs
        healthReason=$script:healthReason}
    if($Level -eq 'PERF'){
        $event['work']=Get-EccUpdateWork
        $event['timingsMs']=$script:restartTimes
    }
    $line=($event | ConvertTo-Json -Depth 6 -Compress)+[Environment]::NewLine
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
    }finally{if($reportLock){$reportLock.Dispose()}}
}

function Format-EccProgressBytes([long]$Count){
    if($Count -ge 1GB){return ('{0:0.##} GiB' -f ($Count/1GB))}
    if($Count -ge 1MB){return ('{0:0.##} MiB' -f ($Count/1MB))}
    if($Count -ge 1KB){return ('{0:0.##} KiB' -f ($Count/1KB))}
    return "$Count B"
}
function Send-EccProgress([string]$Stage,[int]$Percent,[string]$Message,[string]$FileName='',[string]$Detail='',[switch]$Done,[switch]$Failed){
    # Status is advisory. A closed or slow viewer must never interrupt recovery.
    try {
        if(!$Done -and $Stage -ne $script:workerStage -and $Stage -in @('Preparing ECC','Checking installation','Verifying update','Installing update','Restarting ECC','Preparing rollback','Preparing backup','Creating backup','Verifying backup','Checking rollback','Checking write access','Testing backup restore','Checking restored files','Restoring backup')){
            $script:workerStage=$Stage
            Write-WorkerEvent DEBUG Checking "Entered $Stage."
        }
        # Show only public application names. Private backup entries may be
        # named after people, servers or credentials and never go to the viewer.
        if($Stage -notin 'Verifying update','Installing update'){$FileName=''}
        if(!$Done){
            $next=switch($Stage){
                'Verifying update' {'Back up and test recovery, install, then restart'}
                'Checking write access' {'Back up and test recovery before installation'}
                'Preparing backup' {'Copy and verify the backup, then test recovery'}
                'Creating backup' {'Verify the backup, then test recovery'}
                'Verifying backup' {'Test recovery, install, then restart'}
                'Testing backup restore' {'Check restored files, install, then restart'}
                'Checking restored files' {'Install, then restart and check ECC'}
                'Installing update' {'Restart and check ECC'}
                'Restoring backup' {'Reopen the previous desktop'}
                'Restarting ECC' {'Confirm desktop readiness. Windows may then request local monitor approval.'}
            }
            if($next){if($Detail){$Detail+=' | '};$Detail+="Next: $next"}
        }
        $statusPath="$session\Progress.json"
        $tmp="$session\$([IO.Path]::GetRandomFileName())"
        $data=[ordered]@{stage=$Stage;percent=$Percent;message=$Message;file=$FileName;detail=$Detail
            workerPid=$PID;request=$request;done=[bool]$Done;error=[bool]$Failed}
        $bytes=[Text.Encoding]::UTF8.GetBytes(($data|ConvertTo-Json -Compress))
        # The observer may outlive the original session check. Check both
        # endpoints before staging and again for every publication attempt.
        Assert-EccBackupPath $statusPath
        Assert-EccBackupPath $tmp
        $stream=[IO.File]::Open($tmp,'CreateNew','Write','None')
        try{
            try{$stream.Write($bytes,0,$bytes.Length)}finally{$stream.Dispose()}
            for($retry=0;;$retry++){
                try{
                    Assert-EccBackupPath $tmp
                    Assert-EccBackupPath $statusPath
                    if([IO.File]::Exists($statusPath)){[IO.File]::Replace($tmp,$statusPath,[NullString]::Value)}
                    else{[IO.File]::Move($tmp,$statusPath)}
                    $tmp=$null
                    break
                }catch [IO.IOException]{
                    if(!$Done -or $retry -ge 3 -or ($_.Exception.GetBaseException().HResult -band 65535) -notin 32,33){throw}
                    Write-Verbose "[DEBUG] request=$request terminal progress busy retry=$($retry+1)"
                    $script:progressRetries++
                    $pause=[Diagnostics.Stopwatch]::StartNew()
                    try{Start-Sleep -Milliseconds (20 -shl $retry)}
                    finally{$script:progressRetryMs+=$pause.ElapsedMilliseconds}
                }
            }
        }finally{
            if($tmp){Assert-EccBackupPath $tmp; [IO.File]::Delete($tmp)}
        }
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
        catch [IO.IOException]{
            if(($_.Exception.GetBaseException().HResult -band 65535) -ne 32){throw}
            Start-Sleep -Milliseconds 200
        }
    }while($wait.Elapsed.TotalSeconds -lt $Seconds)
    throw 'ECC is still running. Recovery must wait for shutdown.'
}
function Start-WorkerDesktop([string]$SessionToken){
    Assert-EccBackupPath $launcher
    $start=[Diagnostics.ProcessStartInfo]::new($launcher)
    $start.WorkingDirectory=$Root
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.EnvironmentVariables['ECC_UPDATE_REQUEST']=$request
    $start.EnvironmentVariables['ECC_UPDATE_READY']=$script:readyName
    $start.EnvironmentVariables.Remove('ECC_UPDATE_TOKEN')
    if ($SessionToken){$start.EnvironmentVariables['ECC_UPDATE_TOKEN']=$SessionToken}
    return [Diagnostics.Process]::Start($start)
}
function Wait-WorkerDesktop([Diagnostics.Process]$Process){
    # A verified restore or durable commit is final. Observe startup separately
    # and never replay the transaction when the launcher exits or times out.
    $wait=[Diagnostics.Stopwatch]::StartNew()
    try{
        while($wait.Elapsed.TotalSeconds -lt 90){
            if($script:desktopReady.WaitOne(150)){
                if(!$Process.WaitForExit(250)){return}
            }elseif(!$Process.HasExited){continue}
            $script:healthReason="launcher-exited-$($Process.ExitCode)"
            throw 'Desktop exited before startup was confirmed.'
        }
        $script:healthReason='readiness-unconfirmed-90s'
        throw 'Desktop readiness was not confirmed.'
    }finally{$script:workerWaitMs+=$wait.ElapsedMilliseconds}
}
function New-WorkerSignal([string]$Name){
    Assert-EccBackupPath "$session\$Name"
    [IO.File]::Open("$session\$Name",'CreateNew','Write','None').Dispose()
}
function Test-WorkerHealth([string]$Snapshot){
    $script:lease.Dispose()
    $script:lease=$null
    $script:healthLauncher=Start-WorkerDesktop $Token
    $wait=[Diagnostics.Stopwatch]::StartNew()
    $signal="$session\Healthy.txt"
    while($wait.Elapsed.TotalSeconds -lt 60){
        # The packaged launcher waits for the startup script and desktop to exit.
        if($script:healthLauncher){
            if($script:healthLauncher.WaitForExit(250)){
                $script:healthReason="launcher-exited-$($script:healthLauncher.ExitCode)"
                return $false
            }
        }else{Start-Sleep -Milliseconds 250}
        Assert-EccBackupPath $signal
        if(![IO.File]::Exists($signal)){continue}
        Assert-EccBackupPath "$session\HostPid.txt"
        if(([IO.FileInfo]$signal).Length -gt 128 -or [IO.File]::ReadAllText($signal) -cne $Version){$script:healthReason='health-version-mismatch';return $false}
        $child=0
        if(([IO.FileInfo]"$session\HostPid.txt").Length -gt 32 -or
            ![int]::TryParse([IO.File]::ReadAllText("$session\HostPid.txt"),[Globalization.NumberStyles]::None,
                [Globalization.CultureInfo]::InvariantCulture,[ref]$child) -or $child -le 0){
            $script:healthReason='invalid-host-pid'
            return $false
        }
        Assert-EccUserData $Root
        Assert-EccBackupPath $hostLock
        try{
            [IO.File]::Open($hostLock,'Open','ReadWrite','None').Dispose()
            $script:healthReason='host-lock-released'
            return $false
        } catch [IO.IOException] {
            if(($_.Exception.GetBaseException().HResult -band 65535) -ne 32){throw}
        }
        $running=Get-Process -Id $child -ErrorAction SilentlyContinue
        if(!$running){$script:healthReason='host-exited';return $false}
        $running.Dispose()
        return $true
    }
    $script:healthReason='health-timeout-60s'
    return $false
}
$script:lease=$null
$restart=$false
$outcome='Failed'
$script:desktopReady=$null
try{
    $script:readyName='Local\ECC-Preview-'+[guid]::NewGuid().ToString('N')
    $script:desktopReady=[Threading.EventWaitHandle]::new($false,'ManualReset',$script:readyName)
    [void][IO.Directory]::CreateDirectory($session)
    Send-EccProgress 'Preparing ECC' 2 'Waiting for the desktop to close safely.'
    Start-EccProgressWindow
    $script:EccProgressCallback={
        param($step,$percent,$note,$fileName,$detail,$processedBytes,$totalBytes)
        if($null -ne $processedBytes -and $totalBytes -ge 0){
            $detail+=" | $(Format-EccProgressBytes $processedBytes) of $(Format-EccProgressBytes $totalBytes)"
        }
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
        if($old){
            try{if(!$old.WaitForExit(90000)){throw 'Previous ECC host is still running.'}}
            finally{$old.Dispose()}
        }
    }
    $script:lease=Open-HostLease 5
    }finally{$script:workerWaitMs=$timer.ElapsedMilliseconds-$waitStart}
    $script:lastConfirmed='desktop-closed'
    Send-EccProgress 'Checking installation' 5 'Checking the portable folder before making changes.'
    # Validate profile boundaries and bootstrap dependencies first. The capacity
    # walk rechecks all ECC snapshot paths before any replacement.
    Get-EccBackupTree $Root -Installed -CheckOnly -RuntimeOnly:($Action -eq 'Apply') | Out-Null
    Write-WorkerEvent CONTEXT Offline 'Desktop closed and portable installation checked.'
    if($Action -eq 'Apply'){
        if(Test-Path -LiteralPath "$store\Pending.txt"){throw 'Interrupted update needs recovery.'}
        foreach($ext in 'zip','json','json.sig'){
            Assert-EccBackupPath "$Root\Requirements\Updates\$Version\ECC-$Version-win-x64.$ext"
        }
        . "$Root\Modules\PortableRequirements.ps1"
        Send-EccProgress 'Verifying update' 9 'Checking the runtime and signed package.' "ECC-$Version-win-x64.zip"
        $started=$timer.ElapsedMilliseconds
        try{$runtime=Initialize-EccPortableRequirements -Root $Root -Offline}
        finally{$script:restartTimes['prerequisites']=$timer.ElapsedMilliseconds-$started}
        Assert-EccBackupPath $runtime.DotNet
        $dll="$Root\Desktop\Host\bin\Portable\Ecc.Desktop.dll"
        $started=$timer.ElapsedMilliseconds
        try{$signedRows=@(& $runtime.DotNet $dll --extract-update $Version $Channel $Token)}
        finally{$script:restartTimes['verifyAndExtract']=$timer.ElapsedMilliseconds-$started}
        if($LASTEXITCODE -ne 0){throw 'Installed verifier rejected the package.'}
        $files="$session\Files"
        Assert-EccBackupPath $files
        $inventory=@(Get-EccApplicationPaths $Root)
        $payload=@(Get-EccBackupTree $files -WorkPhase payload | Where-Object {!$_.StartsWith('D ')})
        # Require an exact match to the installed verifier's pipe, not a
        # self-consistent inventory derived solely from mutable staging files.
        # Even case-sensitive culture comparisons ignore some file-name
        # characters. The verifier must identify the exact rows on disk.
        $verified=[Collections.Generic.HashSet[string]]::new([string[]]$signedRows,[StringComparer]::Ordinal)
        if(!$signedRows.Count -or $signedRows.Count -ne $payload.Count -or
           $verified.Count -ne $payload.Count -or !$verified.SetEquals([string[]]$payload)){
            throw 'Extracted files differ from signed payload.'
        }
        $byName=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
        foreach($row in $payload){$byName.Add($row.Substring(65),$row)}
        if (!$payload.Count -or $inventory.Count -ne $byName.Count -or
            @($inventory | Where-Object {!$byName.ContainsKey($_)}).Count){
            throw 'Unexpected extracted application inventory.'
        }
        # Apply rows correspond to the managed inventory, independent of
        # archive order and directory enumeration order.
        $payload=@(foreach($item in $inventory){$byName[$item]})
        $addition=@{}
        if($byName.ContainsKey('Modules\PerformanceCounterReader.cs')){
            $addition.VerifiedReaderDigest=$byName['Modules\PerformanceCounterReader.cs'].Substring(0,64)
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
                $script:lastConfirmed='startup-rejected'
                Write-WorkerEvent CONTEXT Rejected "Startup rejected ($script:healthReason). Waiting for the launcher and desktop to exit before restoring files."
                # The launcher can still be preparing the host without owning Host.lock.
                # Wait for both under Handoff.lock. Leave Pending.txt intact on timeout.
                $shutdown=[Diagnostics.Stopwatch]::StartNew()
                try{
                    if($script:healthLauncher -and !$script:healthLauncher.WaitForExit(40000)){
                        throw 'Rejected ECC launcher is still running.'
                    }
                    $script:lease=Open-HostLease ([Math]::Max(0,40-[int]$shutdown.Elapsed.TotalSeconds))
                    $script:lastConfirmed='rejected-desktop-closed'
                }finally{$script:workerWaitMs+=$shutdown.ElapsedMilliseconds}
            }
        }
        try{
            Send-EccProgress 'Checking write access' 14 'Checking storage and permissions before backing up ECC.'
            Invoke-EccOfflineTransaction @addition -Root $Root -ParentRequest $request -RequiredBytes $bytes -PreviousVersion $PreviousVersion -VerifiedTargets $inventory -ApplyVerified {
                $script:lastConfirmed='restore-verified'
                Send-EccProgress 'Installing update' 70 'Backup restored and verified in temporary storage. Installing application files.'
                Copy-EccBackupTree $payload $files $Root -Restore -ApplyPayload -TotalBytes $bytes
            } -ConfirmHealth {
                param($snapshot)
                Send-EccProgress 'Restarting ECC' 94 'Waiting for the updated desktop to pass startup checks.'
                $started=$timer.ElapsedMilliseconds
                try{Test-WorkerHealth $snapshot}
                finally{$script:restartTimes['launcherAndHealth']=$timer.ElapsedMilliseconds-$started}
            } -BeforeRestore $beforeRestore
        }catch{
            if($_.Exception.Message -eq 'Update rejected. Previous files restored.'){
                $restart=$true
                $outcome='Restored'
                $script:lastConfirmed='previous-files-restored'
            }
            throw
        }
        $outcome='Committed'
        $script:lastConfirmed='update-committed'
        New-WorkerSignal 'Accepted.txt'
        $script:lastConfirmed='update-accepted'
        $started=$timer.ElapsedMilliseconds
        try{Wait-WorkerDesktop $script:healthLauncher}
        finally{$script:restartTimes['acceptedToReady']=$timer.ElapsedMilliseconds-$started}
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
    if(!$restart){Send-EccProgress 'Update complete' 100 "ECC $Version passed startup checks." -Done}
}catch{
    $cause=$_.Exception.GetBaseException()
    $failure=$_.Exception.Message
    $hasPending=[IO.File]::Exists("$store\Pending.txt")
    $recovery='Keep Pending.txt and the backup. After ECC and its launcher exit, run Tools\Recover-EccUpdate.ps1.'
    # Manifest verification can fail before BeforeRestore is called. A waiting
    # desktop must still be told to close, without authorizing an unsafe restore.
    if($hasPending -and $script:healthLauncher -and !$script:lease -and ![IO.File]::Exists("$session\Rejected.txt")){
        try{New-WorkerSignal 'Rejected.txt'}
        catch{Write-WorkerEvent CONTEXT Failed 'Unable to signal startup rejection. Confirm desktop shutdown before recovery.'}
    }
    $detail=''
    $backupReason=''
    if($failure -cmatch '\APortable backup (?:Verify|Restore) failed at line [0-9]+\. (category=(?:application|configuration|profiles|logs|manifest|other) operation=(?:verify|read|copy|replace|validate) retries=([0-9]{1,6}) reason=(access-denied|file-in-use|check-incomplete|inventory-mismatch|cancelled))\z'){
        $detail=$Matches[1]
        $backupReason=$Matches[3]
        $script:EccBackupRetries=[Math]::Max($script:EccBackupRetries,[int]$Matches[2])
    }
    $message=if($outcome -eq 'Restored'){"Update rejected and previous files restored. $script:healthReason Check the previous version opens before another update."}
        elseif($outcome -eq 'Committed' -and $script:lastConfirmed -eq 'update-accepted'){"The update was committed and accepted. Desktop readiness could not be confirmed ($script:healthReason). Check whether ECC is running before reopening it and verify the installed version."}
        elseif($outcome -eq 'Committed'){'The update was committed but ECC did not receive the startup confirmation. Wait for the desktop to exit, then reopen ECC and verify the version.'}
        elseif($failure -eq 'Recovery scope is unclear.'){'Recovery scope is unclear. Keep Pending.txt and the backup intact. Verify the intended recovery before restoring files.'}
        elseif($failure -eq 'Cannot separate ECC and game data. Check saved server and backup folders before updating.'){
            if($hasPending){"$failure $recovery"}else{$failure}
        }
        elseif($failure -eq 'Invalid recovery record.'){'Pending.txt has invalid metadata. Keep ECC closed and compare the record with a known good backup.'}
        elseif($failure -eq 'Backup inventory changed.' -or $failure -like 'Portable backup * reason=inventory-mismatch'){'Snapshot verification failed. Keep ECC closed and compare Manifest.txt with a known good backup.'}
        elseif($failure -in 'Previous ECC host is still running.','ECC is still running. Recovery must wait for shutdown.','Rejected ECC launcher is still running.'){
            $outcome='TimedOut'
            $reason=switch -Exact ($failure){
                'Previous ECC host is still running.' {'Desktop did not exit within 90 seconds.'}
                'Rejected ECC launcher is still running.' {'The rejected launcher did not exit within 40 seconds. Restore has not started.'}
                default {'Host lock timed out.'}
            }
            if($hasPending){"$reason $recovery"}else{"$reason Close ECC and confirm exit in Task Manager."}
        }
        elseif($hasPending -and ($backupReason -eq 'file-in-use' -or ($cause.HResult -band 65535) -in 32,33)){
            "Recovery blocked by a file in use. Close other applications using this folder. $recovery"
        }
        elseif($hasPending -and ($backupReason -eq 'access-denied' -or $cause -is [UnauthorizedAccessException])){
            "Recovery access denied. Check read-only attributes and Modify permission on the portable folder. $recovery"
        }
        elseif($failure -eq 'Insufficient space for application recovery.'){
            if($hasPending){"Free space on the ECC drive before recovery. $recovery"}
            else{'Free space on the ECC drive and retry Rollback. No application files were replaced.'}
        }
        elseif($hasPending){"Update interrupted. $recovery"}
        elseif($backupReason -eq 'file-in-use'){'Rollback stopped before changing files. Close programs using the backup and retry Rollback.'}
        elseif($backupReason -eq 'access-denied'){'Rollback stopped before changing files. Check read access to the backup and retry Rollback.'}
        elseif($script:workerStage -in 'Testing backup restore','Checking restored files'){'The temporary restore failed verification. No application files changed. Check available space, the backup manifest and folder permissions before retrying.'}
        elseif($cause -is [UnauthorizedAccessException]){'Access denied. Check Properties > Security for Modify access to the portable ECC folder.'}
        elseif(($cause.HResult -band 65535) -eq 32){'A file is locked. Close other ECC windows and programs using this folder before retrying.'}
        else{switch -Exact ($failure){
            'Installed verifier rejected the package.' {"Package verification failed (exit $LASTEXITCODE). Download the matching signed release again."}
            'Extracted files differ from signed payload.' {'Staged files did not match the signed package. No application files were replaced. Check the drive, then download and verify the release again.'}
            'Insufficient space for backup and update.' {'Free space on the ECC drive for the update, a complete backup and a temporary restore copy before retrying.'}
            'Update target is read-only.' {'ECC cannot replace a read-only application file. Check the installation folder attributes and Modify permissions before retrying.'}
            'Installed application is incomplete.' {'A required ECC application file is missing. Repair the installation from a verified full package before updating.'}
            'No pending update.' {'No pending recovery record. Open ECC and review update history.'}
            'Rollback selection changed.' {'Rollback version changed. Reopen update history and verify the previous version before selecting Rollback.'}
            default {"Stopped during $script:workerStage. Last confirmed $script:lastConfirmed. Check update history and folder access before retrying."}
        }}
    if($detail){$message+=" $detail"}
    if($hasPending -and $script:healthReason){$message+=" Startup rejection=$script:healthReason."}
    if(!$restart){Send-EccProgress 'Update stopped' 0 $message -Done -Failed}
    Write-WorkerEvent ERROR $outcome $message
    Write-WorkerEvent CONTEXT $outcome "Last confirmed $script:lastConfirmed. No automatic update retry."
    throw
}finally{
    try{
        if($restart){
            $script:workerStage='Reopening ECC'
            Write-WorkerEvent DEBUG Restored 'Starting the previous desktop after releasing the handoff.'
            Send-EccProgress 'Reopening ECC' 99 'Previous files restored. Reopening ECC.'
        }
        if(!$restart){Write-WorkerEvent PERF $outcome 'Offline operation elapsed time.'}
    }
    finally{
        if($script:healthLauncher){$script:healthLauncher.Dispose()}
        if($script:lease){$script:lease.Dispose()}
        $handoff.Dispose()
        if(!$restart -and $script:desktopReady){$script:desktopReady.Dispose()}
        if($restart){
            # A normal desktop requires both leases to be free.
            $reopened=$null
            try{
                $started=$timer.ElapsedMilliseconds
                try{
                    $reopened=Start-WorkerDesktop ''
                    Wait-WorkerDesktop $reopened
                }finally{$script:restartTimes['restoredToReady']=$timer.ElapsedMilliseconds-$started}
            }
            catch{
                $reason=if($_.Exception.GetBaseException() -is [ComponentModel.Win32Exception]){"win32-$($_.Exception.GetBaseException().NativeErrorCode)"}else{'launch-failed'}
                $remedy="Previous files restored. ECC could not reopen ($reason). Check launcher permissions and open Start ECC Preview.exe manually."
                if($reopened){$remedy="Previous files restored. Desktop readiness could not be confirmed ($script:healthReason). Check Logs\Startup\Preview.log and whether ECC is running before opening Start ECC Preview.exe manually."}
                Send-EccProgress 'Reopen failed' 100 $remedy -Done -Failed
                Write-WorkerEvent ERROR RelaunchFailed $remedy
                Write-WorkerEvent CONTEXT RelaunchFailed 'Restore completed. No further launch attempts scheduled.'
                Write-WorkerEvent PERF RelaunchFailed 'Elapsed time including desktop launch attempt.'
                throw $remedy
            }finally{
                if($reopened){$reopened.Dispose()}
                $script:desktopReady.Dispose()
            }
            if($Action -eq 'Apply'){Send-EccProgress 'Update stopped' 0 $message -Done -Failed}
            else{Send-EccProgress 'Restored' 100 'Previous files restored. ECC signaled readiness.' -Done}
            Write-WorkerEvent PERF $outcome 'Elapsed time including desktop launch and terminal progress.'
        }
    }
}
