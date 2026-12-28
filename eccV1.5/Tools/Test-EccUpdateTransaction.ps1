#requires -Version 5.1
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
. "$PSScriptRoot\EccUpdateTransaction.ps1"
$fixture=Join-Path $PSScriptRoot ('txn-'+[guid]::NewGuid().ToString('N'))
$app="$fixture\ECC"
$store="$app\Backups\EccUpdates"
try {
    foreach($name in 'Profiles','Config','Modules'){[void][IO.Directory]::CreateDirectory("$app\$name")}
    1..8 | ForEach-Object { [IO.File]::WriteAllText("$app\Profiles\$_.json",("{0}" -f $_)) }
    $settings="$app\Config\settings.json"
    $extra="$app\Modules\PerformanceCounterReader.cs"
    [IO.File]::WriteAllText($settings,'original')
    $apply={ [IO.File]::WriteAllText($settings,'changed'); [IO.File]::WriteAllText($extra,'new') }
    # Supply a synthetic size inventory without filling the operator drive.
    & {
        function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$Sizes) {
            if (!$Sizes) { throw 'Backup started before checking free space.' }
            [long]([IO.DriveInfo]::new($Base.Substring(0,3)).TotalSize)
        }
        try{
            Invoke-EccOfflineTransaction -Root $app -ApplyVerified $apply -ConfirmHealth {$true} -RequiredBytes 4096
            throw 'Accepted oversized backup'
        }catch{if($_.Exception.Message -notlike 'Insufficient space*'){throw}}
    }
    if([IO.File]::ReadAllText($settings) -ne 'original' -or [IO.File]::Exists("$store\Pending.txt")){throw 'Low disk safety failed'}
    Write-Host 'PASS insufficient disk space refused before backup or replacement'
    foreach($health in @({$false},{throw 'startup failed'},{'ambiguous';$true})){
        try{
            Invoke-EccOfflineTransaction -Root $app -ApplyVerified $apply -ConfirmHealth $health -RequiredBytes 4096
            throw 'Unexpected commit'
        }catch{if($_.Exception.Message -ne 'Update rejected. Previous files restored.'){throw}}
        if([IO.File]::ReadAllText($settings) -ne 'original' -or [IO.File]::Exists($extra)){throw 'Restore failed'}
    }
    $id=[guid]::NewGuid().ToString('N')
    New-EccUpdateBackup -Root $app -Destination "$store\$id"
    $hash=Get-EccBackupDigest "$store\$id\Manifest.txt"
    [IO.File]::WriteAllText("$store\$id\Automatic.txt","$id $hash")
    [IO.File]::WriteAllText("$store\Pending.txt","$id $hash")
    & $apply
    try {
        Invoke-EccOfflineTransaction -Root $app -ApplyVerified $apply -ConfirmHealth {$true} -RequiredBytes 0
        throw 'Accepted overlapping update'
    } catch { if($_.Exception.Message -notlike 'Recover the previous*'){throw} }
    Invoke-EccOfflineTransaction -Root $app -Recover
    Invoke-EccOfflineTransaction -Root $app -Recover
    if([IO.File]::ReadAllText($settings) -ne 'original' -or [IO.File]::Exists($extra)){throw 'Recovery failed'}
    Invoke-EccOfflineTransaction -Root $app -ApplyVerified $apply -ConfirmHealth {$true} -RequiredBytes 4096
    if([IO.File]::ReadAllText($settings) -ne 'changed' -or [IO.File]::Exists("$store\Pending.txt")){throw 'Commit failed'}
    foreach($num in 1..8){ if([IO.File]::ReadAllText("$app\Profiles\$num.json") -ne "$num"){throw 'Profile changed'} }
    Write-Host 'PASS rollback, ambiguous health, interrupted update, repeated recovery, success, eight fixture profiles'
} finally {
    if((Resolve-Path -LiteralPath $fixture).Path -eq $fixture -and (Split-Path $fixture) -eq $PSScriptRoot -and (Split-Path $fixture -Leaf) -match '^txn-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $fixture -Force -Recurse
    }
}
