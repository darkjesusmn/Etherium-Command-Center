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

function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$CheckOnly,[switch]$Sizes,[string]$StageName='', [int]$StagePercent=0, [int]$Expected=0) {
    $observer=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    $pulse=[Diagnostics.Stopwatch]::StartNew()
    $hashed=0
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
                $hashed++
                if($StageName -and $observer -and ($hashed -eq 1 -or $pulse.ElapsedMilliseconds -ge 200)){
                    $pulse.Restart()
                    $position=$StagePercent
                    $detail="File $hashed"
                    if($Expected -gt 0){
                        $detail+=" of $Expected"
                        $position+=[int](7*[Math]::Min(1.0,($hashed-1)/$Expected))
                    }
                    & $observer $StageName $position 'Calculating file checksums.' ([IO.Path]::GetFileName($path)) $detail
                }
                "$(Get-EccBackupDigest $path) $relative"
            }
        }
    }
}

function Copy-EccBackupTree([string[]]$Rows,[string]$Source,[string]$Target,[switch]$Restore,[switch]$Rehearse,[Collections.Generic.List[string]]$CreatedFiles) {
    $count=0
    $pulse=[Diagnostics.Stopwatch]::StartNew()
    $report=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    if($Rehearse){$step='Testing backup restore';$start=64;$span=4}
    elseif(!$Restore){$step='Creating backup';$start=25;$span=30}
    elseif($Source -like '*\Backups\EccUpdates\*'){$step='Restoring backup';$start=25;$span=70}
    else{$step='Installing update';$start=70;$span=22}
    foreach ($row in $Rows) {
        $digest,$relative=$row.Split([char[]]' ',2)
        $count++
        if($report -and ($count -eq 1 -or $count -eq $Rows.Count -or $pulse.ElapsedMilliseconds -ge 160)){
            $pulse.Restart()
            & $report $step ($start+[int]($span*($count-1)/$Rows.Count)) 'Checking and copying files.' ([IO.Path]::GetFileName($relative)) "Item $count of $($Rows.Count)"
        }
        $to=[IO.Path]::Combine($Target,$relative)
        if ($Restore) { Assert-EccBackupPath $to }
        if ($digest -eq 'D') {
            [void][IO.Directory]::CreateDirectory($to)
            continue
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($to))
        $from=[IO.Path]::Combine($Source,$relative)
        if ($Rehearse) {
            # Never replace an existing entry in the supposedly empty probe.
            [IO.File]::Copy($from,$to,$false)
            $CreatedFiles.Add($to)
        } elseif ($Restore -and [IO.File]::Exists($to)) {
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

function Invoke-EccBackupOperation([ValidateSet('Create','Verify','Restore')][string]$Action,[string]$Root,[string]$Destination) {
    $ErrorActionPreference='Stop'
    $backupTimer=[Diagnostics.Stopwatch]::StartNew()
    # The enclosing transaction owns the parent. Never use the session token or a path as an ID.
    $parent=Get-Variable offlineTransactionId -ValueOnly -ErrorAction SilentlyContinue
    if($parent -isnot [string] -or $parent -cnotmatch '\A[a-f0-9]{32}\z'){$parent='none'}
    $tag="source=EccUpdateBackup.ps1 request=$([guid]::NewGuid().ToString('N')) parent=$parent action=$Action attempt=1"
    $stage='validate-path'
    $result='failed'
    try {
        Write-Verbose "[DEBUG] Offline backup operation $Action started. $tag stage=$stage"
        $report=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        $dest=[IO.Path]::GetFullPath($Destination).TrimEnd('\')
        Assert-EccBackupPath $dest
        if ($dest -notmatch '^(.+)\\Backups\\EccUpdates\\[a-z0-9_-][a-z0-9_.-]*$') { throw 'Unexpected backup location.' }
        $base=$Matches[1]
        if ($Action -ne 'Verify' -and [IO.Path]::GetFullPath($Root).TrimEnd('\') -ne $base) { throw 'Backup root mismatch.' }
        $files="$dest\Files"
        $manifest="$dest\Manifest.txt"
        if ($Action -eq 'Create') {
            $stage='create-snapshot'
            if($report){& $report 'Preparing backup' 18 'Building a file inventory and calculating checksums.'}
            if (Test-Path -LiteralPath $dest) { throw 'Backup already exists.' }
            [string[]]$original=@(Get-EccBackupTree $base -Installed -StageName 'Preparing backup' -StagePercent 18)
            if (!($original -match '^[A-F0-9]{64} ')) { throw 'Empty installation.' }
            [Array]::Sort($original,[StringComparer]::Ordinal)
            [void][IO.Directory]::CreateDirectory($files)
            Copy-EccBackupTree $original $base $files
            [IO.File]::WriteAllLines($manifest,$original)
        }
        $stage='verify-snapshot'
        Assert-EccBackupPath $files
        Assert-EccBackupPath $manifest
        if($report){
            if($Action -eq 'Create'){& $report 'Verifying backup' 56 'Comparing the backup against the original files.'}
            else{& $report 'Checking rollback' 20 'Verifying the previous installation before restoring files.'}
        }
        if($Action -eq 'Create'){
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Verifying backup' -StagePercent 56 -Expected @($original -notmatch '^D ').Count)
        }else{
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Checking rollback' -StagePercent 20)
        }
        [Array]::Sort($rows,[StringComparer]::Ordinal)
        if (!($rows -match '^[A-F0-9]{64} ') -or
            ![string]::Equals(($rows -join [char]10),([IO.File]::ReadAllLines($manifest) -join [char]10),[StringComparison]::Ordinal)) {
            throw 'Backup inventory mismatch.'
        }
        if ($Action -eq 'Restore') {
            $stage='restore-snapshot'
            # Check for links and developer markers before any writes.
            Get-EccBackupTree $base -Installed -CheckOnly | Out-Null
            Copy-EccBackupTree $rows $files $base -Restore
        }
        $result='verified'
        Write-Verbose "[CONTEXT] $Action completed and the portable backup passed verification. $tag stage=$stage"
    } catch {
        $cause=$_.Exception.GetBaseException()
        $reason=if($_.Exception.Message -eq 'Backup inventory mismatch.'){'inventory-mismatch'}
            elseif($cause -is [UnauthorizedAccessException]){'access-denied'}
            elseif(($cause.HResult -band 65535) -eq 32){'file-in-use'}
            elseif($cause -is [OperationCanceledException]){$result='cancelled';'cancelled'}
            else{'check-incomplete'}
        $next=if($reason -eq 'inventory-mismatch'){'Backup files differ from Manifest.txt. Keep ECC closed and compare the snapshot with a known good copy before recovery.'}
            elseif($reason -eq 'file-in-use'){'Close the application holding the file and verify the backup before recovery.'}
            else{'Keep ECC closed. Check the backup folder permissions and verify Manifest.txt before recovery.'}
        Write-Verbose "[ERROR] Backup $Action $result. $tag stage=$stage reason=$reason. $next"
        Write-Verbose "[CONTEXT] $tag stage=$stage result=$result. No automatic retry. Treat any partial copy as unverified."
        throw "Portable backup $Action failed at line $($_.InvocationInfo.ScriptLineNumber). reason=$reason"
    } finally { Write-Verbose "[PERF] Backup $Action elapsed_ms=$($backupTimer.ElapsedMilliseconds) $tag stage=$stage result=$result queueMs=0 retries=0 skipped=0" }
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
