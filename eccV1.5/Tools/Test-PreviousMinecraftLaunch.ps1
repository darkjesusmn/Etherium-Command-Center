# Windows PowerShell fixture. Only disposable processes in a dedicated local job.
$ErrorActionPreference='Stop'
$repo=Split-Path $PSScriptRoot
if($repo.StartsWith('\\')){throw 'Local desktop required'}
$source=Join-Path $repo 'Desktop\ServerBridge.ps1'
$tokens=$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseFile($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw $errors[0]}
$fn=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Assert-DesktopNoPreviousOwner'},$true)
if(!$fn){throw 'Missing ownership guard'}
. ([scriptblock]::Create($fn.Extent.Text))
Add-Type -Path "$repo\Modules\PriorityLaunchJob.cs"
$Root=[IO.Directory]::CreateDirectory("$repo\Desktop\Host\obj\prev-mc-$([guid]::NewGuid())").FullName
$dir=[IO.Directory]::CreateDirectory("$Root\Synthetic Server").FullName
[void][IO.Directory]::CreateDirectory("$dir\logs")
function Refuse($message){throw [IO.InvalidDataException]::new($message)}
function Get-DesktopOwnerPath($key){Join-Path $Root ($key+'.json')}
function Assert-Blocked($saved){
    ConvertTo-Json -InputObject $saved | Set-Content (Get-DesktopOwnerPath MCSV)
    try{Assert-DesktopNoPreviousOwner MCSV $game;throw 'Prior launcher was still active'}
    catch [IO.InvalidDataException]{if($_.Exception.Message -notlike 'An earlier game*'){throw}}
}
$game=@{KnownGame='Minecraft';Executable='start.bat';FolderPath=$dir;Prefix='MCSV'}
Set-Content "$dir\variables.txt" -Encoding ascii -Value 'WAIT_FOR_USER_INPUT=true','RESTART=false'
Set-Content "$dir\start.bat" -Encoding ascii @'
@echo off
SET SCRIPTDIR=%~dp0
SET PSSCRIPTPATH=%SCRIPTDIR%start.ps1
%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "& '%PSSCRIPTPATH%'" > fixture.log 2>&1
'@
Set-Content "$dir\backup.ps1" -Encoding ascii @'
Set-Content backup-active $PID
$until=[datetime]::UtcNow.AddSeconds(60)
while(!(Test-Path backup-finish) -and [datetime]::UtcNow -lt $until){Start-Sleep -Milliseconds 80}
'@
Set-Content "$dir\start.ps1" -Encoding ascii @'
$ErrorActionPreference='Stop'
function PauseScript {
    # Simulate the final RawUI.ReadKey without requiring an interactive desktop.
    Set-Content prompt $PID
    Start-Sleep -Seconds 60
}
$ExternalVariables=@{WAIT_FOR_USER_INPUT='true'}
$WaitForUserInput = $ExternalVariables['WAIT_FOR_USER_INPUT']
Set-Content parent-id $PID
& "$PSHOME\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File .\backup.ps1
if ("${WaitForUserInput}" -eq "true") {
    PauseScript
}
exit 0
'@
function Wait-ForFixture($marker){
    $deadline=[datetime]::UtcNow.AddSeconds(12)
    while(!(Test-Path "$dir\$marker")){
        if([datetime]::UtcNow -gt $deadline){throw "Missing $marker. Check $dir\fixture.log"}
        Start-Sleep -Milliseconds 100
    }
}
function Assert-Preserved($description,$expectedCount){
    # Windows may add its console host when attaching a console to cmd.exe.
    $members=@($owner.Snapshot() | Where-Object {[Diagnostics.Process]::GetProcessById($_.Pid).ProcessName -ne 'conhost'})
    if($members.Count -ne $expectedCount){throw "$description unexpectedly changed the job"}
    foreach($record in $records){
        if(!$owner.VerifyMember($record.pid,$record.birth)){throw "$description removed an owned launcher"}
    }
}
$owner=[Ecc.PriorityLaunchJob]::StartSuspended("$env:SystemRoot\System32\cmd.exe",'/d /s /c ""'+$dir+'\start.bat""',$dir,$true,$true)
try{
    $owner.Resume()
    Wait-ForFixture backup-active
    $shell=[int](Get-Content "$dir\parent-id")
    $records=@(foreach($m in $owner.Snapshot()){
        if($m.Pid -eq $shell -or $m.Pid -eq $owner.RootProcess.Id){
            [pscustomobject]@{pid=$m.Pid;birth=[string]$m.StartedUtc}
        }
    })
    if($records.Count -ne 2){throw 'Expected cmd and PowerShell launchers'}
    Assert-Blocked $records
    Assert-Preserved 'Active backup' 3
    Set-Content "$dir\backup-finish" 'done'
    Wait-ForFixture prompt
    $bad=@($records|ForEach-Object {[pscustomobject]@{pid=$_.pid;birth=$_.birth}})
    $bad[1].birth=[string]([long]$bad[1].birth-10L)
    Assert-Blocked $bad
    Assert-Preserved 'One matching identity' 2
    Assert-Blocked $records
    Assert-Preserved 'Both identities' 2
    $bad[0].birth=[string]([long]$bad[0].birth-10L)
    ConvertTo-Json -InputObject $bad | Set-Content (Get-DesktopOwnerPath MCSV)
    Assert-DesktopNoPreviousOwner MCSV $game
    Assert-Preserved 'Reused PIDs' 2
    'PASS backup and prior owners protected. Stale identities ignored without terminating processes.'
}finally{
    if(@($owner.Snapshot()).Count){$owner.StopOwnedProcesses();Start-Sleep -Milliseconds 500}
    $owner.Dispose()
}
