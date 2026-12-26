#requires -Version 5.1
# Internal offline worker. Only the host may supply the verified apply and health
# callbacks, after session shutdown. No serialized commands or input from the web.
. "$PSScriptRoot\EccUpdateBackup.ps1"

function Get-EccApplicationPaths([string]$Base) {
    $inventory="$Base\Desktop\Host\Ecc.UpdateFiles.txt"
    Assert-EccBackupPath $inventory
    $seen=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($entry in [IO.File]::ReadAllLines($inventory)){
        if ($entry -cnotmatch '\A(?:Desktop/[\w.-]+\.ps1|Desktop/Web/[\w.-]+\.(?:css|js|html|svg)|Desktop/Host/bin/Portable/[\w.-]+\.(?:dll|json)|Modules/[\w.-]+\.(?:ps1|psm1|cs))\z' -or !$seen.Add($entry)){
            throw 'Invalid application inventory.'
        }
        $entry.Replace('/','\')
    }
    if (!$seen.Contains('Desktop/Host/bin/Portable/Ecc.Desktop.dll')) { throw 'Missing desktop inventory.' }
}

function Assert-EccUserData([string]$Base,[string]$Snapshot) {
    foreach($name in 'Config','Profiles'){
        foreach($dir in "$Base\$name","$Snapshot\Files\$name"){
            Assert-EccBackupPath $dir
        }
        if (![IO.Directory]::Exists("$Base\$name") -and ![IO.Directory]::Exists("$Snapshot\Files\$name")){continue}
        [string[]]$actual=@(Get-EccBackupTree "$Base\$name")
        [string[]]$expected=@(Get-EccBackupTree "$Snapshot\Files\$name")
        [Array]::Sort($actual,[StringComparer]::Ordinal)
        [Array]::Sort($expected,[StringComparer]::Ordinal)
        if (![string]::Equals(($actual -join "`n"),($expected -join "`n"),[StringComparison]::Ordinal)){
            throw 'Settings or profiles changed during startup.'
        }
    }
}

function Invoke-EccOfflineTransaction {
    [CmdletBinding(DefaultParameterSetName='Apply')]
    param(
        [Parameter(Mandatory)][string]$Root,
        [Parameter(Mandatory,ParameterSetName='Apply')][scriptblock]$ApplyVerified,
        [Parameter(Mandatory,ParameterSetName='Apply')][scriptblock]$ConfirmHealth,
        [Parameter(Mandatory,ParameterSetName='Apply')][ValidateRange(0,2147483648)][long]$RequiredBytes,
        [Parameter(Mandatory,ParameterSetName='Recover')][switch]$Recover,
        [Parameter(Mandatory,ParameterSetName='Rollback')][switch]$Rollback,
        [scriptblock]$BeforeRestore,
        [Parameter(Mandatory,ParameterSetName='Rollback')][string]$ExpectedVersion,
        [Parameter(ParameterSetName='Apply')][string]$PreviousVersion
    )
    $ErrorActionPreference='Stop'
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $lock=$null
    try {
        $base=[IO.Path]::GetFullPath($Root).TrimEnd('\')
        $work="$base\Backups\EccUpdates"
        $pending="$work\Pending.txt"
        $lease="$work\Update.lock"
        Assert-EccBackupPath $lease
        Assert-EccBackupPath $pending
        if (![IO.Directory]::Exists($base) -or [IO.Directory]::Exists("$base\ECC-Git") -or
            [IO.Directory]::Exists("$base\ECC-Signing") -or [IO.Directory]::Exists("$base\.git")) { throw 'Expected a packaged installation.' }
        $drive=New-Object IO.DriveInfo([IO.Path]::GetPathRoot($base))
        if ($drive.DriveType -ne 'Fixed') { throw 'Use a local fixed drive.' }
        [void][IO.Directory]::CreateDirectory($work)
        $lock=[IO.File]::Open($lease,'OpenOrCreate','ReadWrite','None')
        Write-Verbose '[DEBUG] Acquired the offline update lock.'
        if ($Rollback) {
            if (Test-Path -LiteralPath $pending) { throw 'Recover the previous interrupted update first.' }
            $commits=foreach($folder in [IO.Directory]::GetDirectories($work)){
                if ([IO.Path]::GetFileName($folder) -cnotmatch '^[a-f0-9]{32}$'){continue}
                $marker="$folder\Committed.txt"
                Assert-EccBackupPath $marker
                if ([IO.File]::Exists($marker)){ [IO.FileInfo]::new($marker) }
            }
            $last=$commits | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
            if (!$last){throw 'No committed update available.'}
            $folder=$last.DirectoryName
            Assert-EccBackupPath "$folder\Previous.txt"
            if (([IO.FileInfo]"$folder\Previous.txt").Length -gt 128 -or
                [IO.File]::ReadAllText("$folder\Previous.txt") -cne $ExpectedVersion){ throw 'Rollback selection changed.' }
            Assert-EccBackupPath "$folder\Manifest.txt"
            if ($last.Length -gt 128 -or [IO.File]::ReadAllText($last.FullName) -cne "$($last.Directory.Name) $(Get-EccBackupDigest "$folder\Manifest.txt")"){throw 'Invalid commit.'}
            Test-EccUpdateBackup $folder
            Get-EccApplicationPaths "$folder\Files" | Out-Null
            $manual="$folder\Manual.txt"
            Assert-EccBackupPath $manual
            if (![IO.File]::Exists($manual)){[IO.File]::Open($manual,'CreateNew').Dispose()}
            [IO.File]::Move($last.FullName,$pending)
        }
        if ($Recover -or $Rollback) {
            if (![IO.File]::Exists($pending)) { return }
            if (([IO.FileInfo]$pending).Length -gt 128) { throw 'Invalid recovery record.' }
            $record=[IO.File]::ReadAllText($pending)
            if ($record -cnotmatch '\A([0-9a-f]{32}) ([A-F0-9]{64})\z') { throw 'Invalid recovery record.' }
            $id=$Matches[1]
            $digest=$Matches[2]
            $destination="$work\$id"
        } else {
            if (Test-Path -LiteralPath $pending) { throw 'Recover the previous interrupted update first.' }
            $id=[guid]::NewGuid().ToString('N')
            $destination="$work\$id"
            [long]$needed=$RequiredBytes+64MB
            foreach ($line in Get-EccBackupTree $base -Installed -Sizes) {
                if ($line -is [long]) { $needed+=$line+4096 }
            }
            if ($drive.AvailableFreeSpace -lt $needed) { throw 'Insufficient space for backup and update.' }
            New-EccUpdateBackup -Root $base -Destination $destination
            if ($PreviousVersion){[IO.File]::WriteAllText("$destination\Previous.txt",$PreviousVersion)}
            $digest=Get-EccBackupDigest "$destination\Manifest.txt"
            $temp="$work\$id.tmp"
            $stream=[IO.File]::Open($temp,'CreateNew','Write','None')
            try {
                $data=[Text.Encoding]::ASCII.GetBytes("$id $digest")
                $stream.Write($data,0,$data.Length)
                $stream.Flush($true)
            } finally { $stream.Dispose() }
            [IO.File]::Move($temp,$pending)
            try {
                Write-Verbose '[CONTEXT] Full backup verified. Waiting for application health confirmation.'
                $null=& $ApplyVerified
                $health=@(& $ConfirmHealth $destination)
                if ($health.Count -ne 1 -or $health[0] -isnot [bool] -or !$health[0]) { throw 'Health unconfirmed.' }
                if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
                [IO.File]::Move($pending,"$destination\Committed.txt")
                Write-Verbose '[CONTEXT] Startup health confirmed. Previous version retained.'
                return
            } catch { Write-Verbose '[ERROR] Update failed. Restoring the verified pre-update files.' }
        }
        Assert-EccBackupPath "$destination\Manifest.txt"
        if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
        if ($BeforeRestore){$null=& $BeforeRestore}
        Assert-EccBackupPath "$destination\Manual.txt"
        if ([IO.File]::Exists("$destination\Manual.txt")){
            Test-EccUpdateBackup $destination
            $paths=@(Get-EccApplicationPaths "$destination\Files")
            $rows=[IO.File]::ReadAllLines("$destination\Manifest.txt") | Where-Object {
                !$_.StartsWith('D ') -and $paths -ccontains $_.Substring(65)
            }
            Copy-EccBackupTree $rows "$destination\Files" $base -Restore
        } else {
            Restore-EccUpdateBackup -Root $base -Destination $destination
        }
        # Only new application-owned path in the current transition from the offline base.
        $added='Modules\PerformanceCounterReader.cs'
        if (![IO.File]::Exists("$destination\Files\$added") -and [IO.File]::Exists("$base\$added")) {
            Assert-EccBackupPath "$base\$added"
            [IO.File]::Move("$base\$added","$destination\Added-$([guid]::NewGuid().ToString('N')).cs")
        }
        [IO.File]::Move($pending,"$destination\RolledBack.txt")
        Write-Verbose '[CONTEXT] Restored the verified backup. No automatic retry scheduled.'
        if (!$Recover -and !$Rollback) { throw 'Update rejected. Previous files restored.' }
    } catch {
        Write-Verbose '[ERROR] Offline transaction stopped. Check recovery status before starting ECC.'
        throw
    } finally {
        if ($lock) { $lock.Dispose() }
        Write-Verbose "[PERF] Offline transaction elapsed_ms=$($clock.ElapsedMilliseconds)"
    }
}
