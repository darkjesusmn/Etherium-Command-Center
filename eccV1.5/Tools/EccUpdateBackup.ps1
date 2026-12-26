#requires -Version 5.1
# Dot-source only in the offline updater worker. The caller owns the install lock.
function Assert-EccBackupPath([string]$Path) {
    if ($Path -notmatch '^[a-z]:\\' -or $Path.Substring(2).Contains(':')) { throw 'Expected local backup paths.' }
    $part=$Path.Substring(0,3)
    foreach ($name in $Path.Substring(3).Split('\')) {
        if (!$name -or $name -match '[. ]$') { throw 'Ambiguous backup path.' }
        $part=[IO.Path]::Combine($part,$name)
        try { $attributes=[IO.File]::GetAttributes($part) }
        catch [IO.FileNotFoundException] { continue }
        catch [IO.DirectoryNotFoundException] { continue }
        if ($attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Linked backup paths are forbidden.' }
    }
}

function Get-EccBackupDigest([string]$Path) {
    $hash=[Security.Cryptography.SHA256]::Create()
    try {
        $stream=[IO.File]::OpenRead($Path)
        try { [BitConverter]::ToString($hash.ComputeHash($stream)).Replace('-','') }
        finally { $stream.Dispose() }
    } finally { $hash.Dispose() }
}

function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$CheckOnly,[switch]$Sizes) {
    $pending=New-Object 'Collections.Generic.Stack[string]'
    $pending.Push($Base)
    while ($pending.Count) {
        foreach ($path in [IO.Directory]::GetFileSystemEntries($pending.Pop())) {
            $relative=$path.Substring($Base.Length+1)
            if ($relative -match '^(?:Backups\\EccUpdates|Requirements\\Updates)$') {
                if ($Installed) { continue }
                throw 'Unexpected updater work in backup.'
            }
            if ($relative -match '^(?:\.git|ECC-Git|ECC-Signing|Desktop\\Host\\[^\\]+\.csproj)$') {
                throw 'Developer installations cannot be updated.'
            }
            $attributes=[IO.File]::GetAttributes($path)
            if (($attributes -band [IO.FileAttributes]::ReparsePoint) -or $relative -match '[. ]$') {
                throw 'Unsafe entry in portable installation.'
            }
            if ($attributes -band [IO.FileAttributes]::Directory) {
                $pending.Push($path)
                "D $relative"
            } elseif ($Sizes) {
                ([IO.FileInfo]::new($path)).Length
            } elseif (!$CheckOnly) {
                "$(Get-EccBackupDigest $path) $relative"
            }
        }
    }
}

function Copy-EccBackupTree([string[]]$Rows,[string]$Source,[string]$Target,[switch]$Restore) {
    foreach ($row in $Rows) {
        $digest,$relative=$row.Split([char[]]' ',2)
        $to=[IO.Path]::Combine($Target,$relative)
        if ($Restore) { Assert-EccBackupPath $to }
        if ($digest -eq 'D') {
            [void][IO.Directory]::CreateDirectory($to)
            continue
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($to))
        $from=[IO.Path]::Combine($Source,$relative)
        if ($Restore -and [IO.File]::Exists($to)) {
            if ((Get-EccBackupDigest $to) -ceq $digest) { continue }
            # Replace the directory entry without writing through a hard link.
            $temp=[IO.Path]::Combine([IO.Path]::GetDirectoryName($to),[IO.Path]::GetRandomFileName())
            [IO.File]::Copy($from,$temp)
            try {
                if ((Get-EccBackupDigest $temp) -cne $digest) { throw 'Restore source changed.' }
                [IO.File]::Replace($temp,$to,[NullString]::Value)
            } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
        } else { [IO.File]::Copy($from,$to) }
        if ((Get-EccBackupDigest $to) -cne $digest) { throw 'Backup copy verification failed.' }
    }
}

function Invoke-EccBackupOperation([string]$Action,[string]$Root,[string]$Destination) {
    $ErrorActionPreference='Stop'
    $timer=[Diagnostics.Stopwatch]::StartNew()
    try {
        Write-Verbose "[DEBUG] Offline backup operation $Action started."
        $dest=[IO.Path]::GetFullPath($Destination).TrimEnd('\')
        Assert-EccBackupPath $dest
        if ($dest -notmatch '^(.+)\\Backups\\EccUpdates\\[a-z0-9_-][a-z0-9_.-]*$') { throw 'Unexpected backup location.' }
        $base=$Matches[1]
        if ($Action -ne 'Verify' -and [IO.Path]::GetFullPath($Root).TrimEnd('\') -ne $base) { throw 'Backup root mismatch.' }
        $files="$dest\Files"
        $manifest="$dest\Manifest.txt"
        if ($Action -eq 'Create') {
            if (Test-Path -LiteralPath $dest) { throw 'Backup already exists.' }
            [string[]]$original=@(Get-EccBackupTree $base -Installed)
            if (!($original -match '^[A-F0-9]{64} ')) { throw 'Empty installation.' }
            [Array]::Sort($original,[StringComparer]::Ordinal)
            [void][IO.Directory]::CreateDirectory($files)
            Copy-EccBackupTree $original $base $files
            [IO.File]::WriteAllLines($manifest,$original)
        }
        Assert-EccBackupPath $files
        Assert-EccBackupPath $manifest
        [string[]]$rows=@(Get-EccBackupTree $files)
        [Array]::Sort($rows,[StringComparer]::Ordinal)
        if (!($rows -match '^[A-F0-9]{64} ') -or
            ![string]::Equals(($rows -join [char]10),([IO.File]::ReadAllLines($manifest) -join [char]10),[StringComparison]::Ordinal)) {
            throw 'Backup inventory mismatch.'
        }
        if ($Action -eq 'Restore') {
            # Check for links and developer markers before any writes.
            Get-EccBackupTree $base -Installed -CheckOnly | Out-Null
            Copy-EccBackupTree $rows $files $base -Restore
        }
        Write-Verbose "[CONTEXT] $Action completed and the portable backup passed verification."
    } catch {
        Write-Verbose "[ERROR] Backup $Action failed. Keep the installation offline pending review."
        throw "Portable backup $Action failed at line $($_.InvocationInfo.ScriptLineNumber)."
    } finally { Write-Verbose "[PERFORMANCE] Backup $Action elapsed_ms=$($timer.ElapsedMilliseconds)" }
}

function New-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Create $Root $Destination
}
function Test-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Verify '' $Destination
}
function Restore-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Restore $Root $Destination
}
