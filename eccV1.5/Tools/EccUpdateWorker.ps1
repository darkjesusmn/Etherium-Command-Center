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
$pattern='\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z'
if ($Token -cnotmatch '\A[a-f0-9]{32}\z' -or $Version.Length -gt 64 -or $PreviousVersion.Length -gt 64 -or
    (($Version -or $Action -ne 'Recover') -and $Version -cnotmatch $pattern) -or
    ($Action -eq 'Apply' -and ($PreviousVersion -cnotmatch $pattern -or !$Channel -or
      ($Version.Contains('-') -ne ($Channel -eq 'Beta'))))){throw 'Invalid update request.'}
$Root=$Root.TrimEnd('\')
if ($Root -notmatch '^[a-z]:\\.' -or [IO.Path]::GetFullPath($Root) -ne $Root -or
    "$Root\Tools" -ne $PSScriptRoot -or [IO.DriveInfo]::new($Root.Substring(0,3)).DriveType -ne 'Fixed'){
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

function Write-WorkerEvent([string]$Level,[string]$Outcome,[string]$Message){
    Write-Verbose "[$Level] $Message"
    $event=[ordered]@{timestamp=[DateTime]::UtcNow.ToString('o');actor='Worker';version=$Version
        message=$Message;outcome=$Outcome;elapsedMs=$timer.ElapsedMilliseconds;level=$Level;action=$Action;token=$Token}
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
        if(([IO.FileInfo]$signal).Length -gt 128 -or [IO.File]::ReadAllText($signal) -cne $Version){return $false}
        $child=[int][IO.File]::ReadAllText("$session\HostPid.txt")
        Assert-EccUserData $Root $Snapshot
        Assert-EccBackupPath $hostLock
        try{
            [IO.File]::Open($hostLock,'Open','ReadWrite','None').Dispose()
            return $false
        } catch [IO.IOException] {
            if(($_.Exception.HResult -band 65535) -ne 32){throw}
        }
        return ($child -gt 0 -and $null -ne (Get-Process -Id $child -ErrorAction SilentlyContinue))
    }
    return $false
}
[void][IO.Directory]::CreateDirectory($store)
$handoff=[IO.File]::Open("$store\Handoff.lock",'OpenOrCreate','ReadWrite','None')
$script:lease=$null
$restart=$false
$outcome='Failed'
try{
    [void][IO.Directory]::CreateDirectory($session)
    New-WorkerSignal 'Armed.txt'
    Write-WorkerEvent DEBUG Started 'Offline handoff acquired.'
    if($HostPid){
        $old=Get-Process -Id $HostPid -ErrorAction SilentlyContinue
        if($old -and !$old.WaitForExit(90000)){throw 'Previous ECC host is still running.'}
    }
    $script:lease=Open-HostLease 5
    Get-EccBackupTree $Root -Installed -CheckOnly | Out-Null
    Write-WorkerEvent CONTEXT Offline 'Desktop closed and portable installation checked.'
    if($Action -eq 'Apply'){
        if(Test-Path -LiteralPath "$store\Pending.txt"){throw 'Interrupted update needs recovery.'}
        foreach($ext in 'zip','json','json.sig'){
            Assert-EccBackupPath "$Root\Requirements\Updates\$Version\ECC-$Version-win-x64.$ext"
        }
        . "$Root\Modules\PortableRequirements.ps1"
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
        $beforeRestore={
            if(!$script:lease){
                New-WorkerSignal 'Rejected.txt'
                $script:lease=Open-HostLease 40
            }
        }
        try{
            Invoke-EccOfflineTransaction -Root $Root -RequiredBytes $bytes -PreviousVersion $PreviousVersion -ApplyVerified {
                Copy-EccBackupTree $payload $files $Root -Restore
            } -ConfirmHealth {param($snapshot) Test-WorkerHealth $snapshot} -BeforeRestore $beforeRestore
        }catch{
            if($_.Exception.Message -eq 'Update rejected. Previous files restored.'){
                $restart=$true
                $outcome='Restored'
            }
            throw
        }
        New-WorkerSignal 'Accepted.txt'
        $outcome='Committed'
    }else{
        if($Action -eq 'Recover'){
            if(![IO.File]::Exists("$store\Pending.txt")){throw 'No pending update.'}
            Invoke-EccOfflineTransaction -Root $Root -Recover
        }else{
            Invoke-EccOfflineTransaction -Root $Root -Rollback -ExpectedVersion $Version
        }
        $outcome='Restored'
        $restart=$true
    }
    Write-WorkerEvent CONTEXT $outcome 'Offline operation completed.'
}catch{
    $message=if($outcome -eq 'Restored'){'Update rejected and previous files restored.'}
        elseif([IO.File]::Exists("$store\Pending.txt")){'Update interrupted. Close ECC and run Tools\Recover-EccUpdate.ps1.'}
        else{"Offline operation stopped at line $($_.InvocationInfo.ScriptLineNumber). Check the package and installation."}
    Write-WorkerEvent ERROR $outcome $message
    throw
}finally{
    try{Write-WorkerEvent PERF $outcome 'Offline operation elapsed time.'}
    finally{
        if($script:lease){$script:lease.Dispose()}
        $handoff.Dispose()
        if($restart){Start-WorkerDesktop ''}
    }
}
