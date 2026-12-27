#requires -Version 5.1
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
. "$PSScriptRoot\EccUpdateBackup.ps1"
function Assert-BackupRefused([scriptblock]$Action) {
    try { & $Action } catch { if ($_.Exception.Message -like 'Portable backup * failed*') { return }; throw }
    throw 'Expected backup operation to fail.'
}
$work=Join-Path $PSScriptRoot ('ecc-u08-'+[guid]::NewGuid().ToString('N'))
$app="$work\Portable ECC"
$dest="$app\Backups\EccUpdates\trial"
try {
    $data=@{}
    1..8 | ForEach-Object {
        $data["Profiles\Server $_.json"]='{"id":'+$_+',"server":"external","mods":"outside"}'
    }
    foreach ($item in 'Config\Settings.json','Config\Credentials.bin','Config\Schedules.json','Config\Discord rules.json','Artwork\icon.png','Logs\History.txt','Layouts\personal.json','Start.bat','Desktop\Host\bin\Portable\Ecc.Desktop.dll') {
        $data[$item]="fixture $item"
    }
    foreach ($item in $data.Keys) {
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName("$app\$item"))
        [IO.File]::WriteAllText("$app\$item",$data[$item])
    }
    foreach ($dir in 'Backups\EccUpdates\prior','Requirements\Updates','empty') {
        [void][IO.Directory]::CreateDirectory("$app\$dir")
    }
    [IO.File]::WriteAllText("$app\Requirements\Updates\job",'transient')
    [IO.File]::WriteAllText("$app\Backups\EccUpdates\prior\old",'old')
    Assert-BackupRefused { New-EccUpdateBackup $app "$work\Backups\EccUpdates\other" }
    $lock=[IO.File]::Open("$app\Start.bat",'Open','ReadWrite','None')
    try { Assert-BackupRefused { New-EccUpdateBackup $app "$dest-locked" } } finally { $lock.Dispose() }
    New-EccUpdateBackup $app $dest
    Test-EccUpdateBackup $dest
    Assert-BackupRefused { New-EccUpdateBackup $app $dest }
    if ((Test-Path "$dest\Files\Backups\EccUpdates") -or (Test-Path "$dest\Files\Requirements\Updates")) { throw 'Recursive backup.' }
    foreach ($item in $data.Keys) { [IO.File]::WriteAllText("$app\$item",'changed') }
    [IO.File]::Delete("$app\Profiles\Server 1.json")
    [IO.Directory]::Delete("$app\empty")
    [IO.File]::WriteAllText("$dest\Files\Start.bat",'bad')
    Assert-BackupRefused { Test-EccUpdateBackup $dest }
    Assert-BackupRefused { Restore-EccUpdateBackup $app $dest }
    if ([IO.File]::ReadAllText("$app\Config\Credentials.bin") -ne 'changed') { throw 'Partial unverified restore.' }
    [IO.File]::WriteAllText("$dest\Files\Start.bat",$data['Start.bat'])
    Restore-EccUpdateBackup $app $dest
    Restore-EccUpdateBackup $app $dest
    foreach ($item in $data.Keys) {
        if ([IO.File]::ReadAllText("$app\$item") -cne $data[$item]) { throw 'Restore mismatch.' }
    }
    if (![IO.Directory]::Exists("$app\empty")) { throw 'Empty directory lost.' }
    [void][IO.Directory]::CreateDirectory("$work\external")
    [IO.File]::WriteAllText("$work\external\sentinel",'untouched')
    [void](New-Item -ItemType Junction -Path "$app\linked" -Target "$work\external")
    try {
        Assert-BackupRefused { New-EccUpdateBackup $app "$dest-link" }
        Assert-BackupRefused { Restore-EccUpdateBackup $app $dest }
    } finally { [IO.Directory]::Delete("$app\linked") }
    if ([IO.File]::ReadAllText("$work\external\sentinel") -ne 'untouched') { throw 'External file changed.' }
    [void][IO.Directory]::CreateDirectory("$app\ECC-Signing")
    Assert-BackupRefused { New-EccUpdateBackup $app "$dest-dev" }
    Assert-BackupRefused { Restore-EccUpdateBackup $app $dest }
    [IO.File]::AppendAllText("$dest\Manifest.txt",'bad')
    Assert-BackupRefused { Test-EccUpdateBackup $dest }
    "PASS Windows engine $($PSVersionTable.PSVersion), 8 synthetic profiles, $($data.Count) files, tamper, lock, developer guard, exclusions and repeat restore."
} finally {
    if ($work -eq [IO.Path]::GetFullPath($work) -and (Split-Path $work -Leaf) -match '^ecc-u08-[0-9a-f]{32}$' -and (Test-Path -LiteralPath $work)) {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
