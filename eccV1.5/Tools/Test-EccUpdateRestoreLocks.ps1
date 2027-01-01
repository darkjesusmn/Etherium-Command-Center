#requires -Version 5.1
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
$app=Join-Path $PSScriptRoot ('restore-lock-'+[guid]::NewGuid().ToString('N'))
$id=[guid]::NewGuid().ToString('N')
$store="$app\Backups\EccUpdates"
$snapshot="$store\$id"
$relative='Desktop\Web\mod-view.js'
$target="$app\$relative"
$saved="$snapshot\Files\$relative"

function Invoke-LockedRecovery([string]$Path,[string]$Share,[string]$Expected,[switch]$Release) {
    $messages=[Collections.Generic.List[string]]::new()
    $failure=''
    $handle=[IO.File]::Open($Path,'Open','Read',$Share)
    try {
        Invoke-EccOfflineTransaction -Root $app -Recover -Verbose 4>&1 | ForEach-Object {
            if ($_ -is [Management.Automation.VerboseRecord]) {
                $messages.Add($_.Message)
                # Release at the actual retry boundary, independent of machine speed.
                if ($Release -and $_.Message -like '*Waiting for file access.*') { $handle.Dispose() }
            }
        }
    } catch { $failure=$_.Exception.Message }
    finally { $handle.Dispose() }
    $events=@($messages -match 'source=EccUpdateBackup.ps1')
    if (!$events -or $messages -match 'mod-view\.js|restore-lock-' -or $failure -match 'mod-view\.js|restore-lock-') { throw 'Missing or unsafe diagnostics.' }
    $retries=if ($Release) {1} else {3}
    if (@($events -match 'Waiting for file access.').Count -ne $retries -or
        $events[-1] -notmatch "^\[PERF\].*retries=$retries " -or
        !($messages -match "^\[PERF\] Offline transaction .*retries=$retries ") -or
        !($events -match '^\[CONTEXT\]') -or !($events -match "^\[DEBUG\].*category=application operation=$Expected reason=file-in-use")) {
        throw "Incorrect retry telemetry for $Expected."
    }
    if ($Release) {
        if ($failure -or $events -match '^\[ERROR\]' -or [IO.File]::ReadAllText($target) -cne '{"state":"original"}' -or
            [IO.File]::Exists("$store\Pending.txt") -or [IO.File]::ReadAllText("$snapshot\RolledBack.txt") -cne $record) { throw 'Transient lock recovery failed.' }
    } elseif ($failure -notlike "Portable backup Restore failed *category=application operation=$Expected retries=3 reason=file-in-use" -or
              @($events -match '^\[ERROR\]').Count -ne 1 -or [IO.File]::ReadAllText($target) -cne '{"state":"candidate"}' -or
              [IO.File]::ReadAllText("$store\Pending.txt") -cne $record -or [IO.File]::Exists("$snapshot\RolledBack.txt")) {
        throw "Persistent lock recovery failed for $Expected."
    }
    if ([IO.Directory]::GetFiles("$app\Desktop\Web").Count -ne 1 -or [IO.File]::ReadAllText($saved) -cne '{"state":"original"}') { throw 'Leaked temporary file or changed snapshot.' }
    if ([IO.File]::ReadAllText("$app\Profiles\user.json") -cne '{"preserve":true}' -or
        [IO.Directory]::Exists("$snapshot\Files\Profiles")) { throw 'Profile entered application recovery.' }
    Test-EccUpdateBackup $snapshot
}

try {
    [void][IO.Directory]::CreateDirectory("$app\Tools")
    foreach($tool in 'EccUpdateTransaction.ps1','EccUpdateBackup.ps1'){
        [IO.File]::Copy("$PSScriptRoot\$tool","$app\Tools\$tool")
    }
    . "$app\Tools\EccUpdateTransaction.ps1"
    [void][IO.Directory]::CreateDirectory("$app\Desktop\Host\bin\Portable")
    [void][IO.Directory]::CreateDirectory("$app\Desktop\Web")
    [IO.File]::WriteAllLines("$app\Desktop\Host\Ecc.UpdateFiles.txt",[string[]]@('Desktop/Host/bin/Portable/Ecc.Desktop.dll','Desktop/Web/mod-view.js'))
    [IO.File]::WriteAllText("$app\Desktop\Host\bin\Portable\Ecc.Desktop.dll",'application')
    [void][IO.Directory]::CreateDirectory("$app\Profiles")
    [IO.File]::WriteAllText("$app\Profiles\user.json",'{"preserve":true}')
    [IO.File]::WriteAllText($target,'{"state":"original"}')
    New-EccUpdateBackup $app $snapshot
    $record="$id $(Get-EccBackupDigest "$snapshot\Manifest.txt")"
    [IO.File]::WriteAllText("$snapshot\Automatic.txt",$record)
    [IO.File]::WriteAllText("$store\Pending.txt",$record)
    [IO.File]::WriteAllText($target,'{"state":"candidate"}')
    Invoke-LockedRecovery $saved None verify
    Invoke-LockedRecovery $target None read
    [IO.File]::SetAttributes($saved,'ReadOnly')
    try {
        Invoke-LockedRecovery $target Read replace
        if (!([IO.File]::GetAttributes($saved) -band [IO.FileAttributes]::ReadOnly)) { throw 'Snapshot attributes changed.' }
    } finally { [IO.File]::SetAttributes($saved,'Normal') }
    [IO.File]::SetAttributes($target,'ReadOnly')
    try {
        try { Invoke-EccOfflineTransaction -Root $app -Recover; throw 'Read-only file replaced.' }
        catch { if ($_.Exception.Message -notlike 'Portable backup Restore failed *category=application operation=replace retries=0 reason=access-denied') { throw } }
    } finally { [IO.File]::SetAttributes($target,'Normal') }
    $handle=[IO.File]::Open($target,'Open','Read','Read')
    try {
        Invoke-EccOfflineTransaction -Root $app -Recover -Verbose 4>&1 | ForEach-Object {
            if ($_ -is [Management.Automation.VerboseRecord] -and $_.Message -like '*Waiting for file access.*') {
                $handle.Dispose()
                [IO.File]::WriteAllText($saved,'tampered')
            }
        }
        throw 'Snapshot changed during retry but restoration succeeded.'
    } catch {
        if ($_.Exception.Message -notlike 'Portable backup Restore failed *category=application operation=copy retries=1 reason=inventory-mismatch') { throw }
    } finally { $handle.Dispose() }
    if ([IO.File]::ReadAllText($target) -cne '{"state":"candidate"}' -or [IO.File]::ReadAllText("$store\Pending.txt") -cne $record) { throw 'Unverified source changed installation.' }
    [IO.File]::WriteAllText($saved,'{"state":"original"}')
    Invoke-LockedRecovery $target Read replace -Release
    "PASS Windows engine $($PSVersionTable.PSVersion), snapshot and target locks, read-only refusal, tamper on retry, transient replacement, bounded retries, private diagnostics, retained pending record and verified recovery."
} finally {
    if ([IO.Path]::GetFullPath($app) -eq $app -and [IO.Path]::GetDirectoryName($app) -eq $PSScriptRoot -and
        [IO.Path]::GetFileName($app) -match '^restore-lock-[a-f0-9]{32}$' -and [IO.Directory]::Exists($app)) {
        Remove-Item -LiteralPath $app -Recurse -Force
    }
}
