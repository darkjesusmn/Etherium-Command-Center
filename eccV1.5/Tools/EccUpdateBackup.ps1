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

# One bounded set of stage records per offline worker. Never log file names.
function Start-EccUpdateWork {
    $script:EccUpdateWork=[pscustomobject]@{
        trees=[Collections.Generic.List[object]]::new()
        copies=[Collections.Generic.List[object]]::new()
        deletedFiles=0
    }
}

function Get-EccUpdateWork {
    Get-Variable EccUpdateWork -Scope Script -ValueOnly -ErrorAction SilentlyContinue
}

function Get-EccBackupDigest([string]$Path,[ref]$Length) {
    $hash=[Security.Cryptography.SHA256]::Create()
    try {
        $stream=[IO.File]::OpenRead($Path)
        try {
            $digest=[BitConverter]::ToString($hash.ComputeHash($stream)).Replace('-','')
            if ($Length) { $Length.Value=$stream.Position }
            $digest
        }
        finally { $stream.Dispose() }
    } finally { $hash.Dispose() }
}

function Get-EccBackupFileCategory([string]$Relative) {
    switch -Regex ($Relative) {
        '^Config\\' {'configuration';return}
        '^Profiles\\' {'profiles';return}
        '^Logs\\' {'logs';return}
        '^(Desktop|Modules|Tools)\\|^[^\\]+\.(exe|bat|ps1)$' {'application';return}
        default {'other'}
    }
}

function Get-EccBackupFailureReason([Exception]$ErrorObject) {
    $cause=$ErrorObject.GetBaseException()
    if ($ErrorObject.Message -in 'Backup inventory mismatch.','Restore source changed.') { return 'inventory-mismatch' }
    if ($cause -is [UnauthorizedAccessException]) { return 'access-denied' }
    if ($cause -is [IO.IOException] -and ($cause.HResult -band 65535) -in 32,33) { return 'file-in-use' }
    if ($cause -is [OperationCanceledException]) { return 'cancelled' }
    'check-incomplete'
}

# Retry only sharing/lock violations. Bound the wait per file and across the
# operation. The caller must recheck paths and verify content on each attempt.
function Wait-EccBackupFile([hashtable]$Io,[Exception]$ErrorObject,[int]$Retry) {
    if ($Retry -ge 3 -or $Io.Retries -ge 12 -or (Get-EccBackupFailureReason $ErrorObject) -ne 'file-in-use') { return $false }
    $delay=150 -shl $Retry
    $Io.Retries++
    # Count across both rollback verifications and the subsequent copy without
    # changing each operation's retry budget or returning extra pipeline data.
    if (Get-Variable EccBackupRetries -Scope Script -ErrorAction SilentlyContinue) { $script:EccBackupRetries++ }
    Write-Verbose "[DEBUG] Waiting for file access. $($Io.Tag) category=$($Io.Category) operation=$($Io.Operation) reason=file-in-use retry=$($Io.Retries) delayMs=$delay"
    Start-Sleep -Milliseconds $delay
    return $true
}

function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$CheckOnly,[switch]$Sizes,[string]$StageName='', [int]$StagePercent=0, [int]$Expected=0,[hashtable]$Io,
    [ValidateSet('payload','userData','snapshotData','other')][string]$WorkPhase='other',[switch]$RuntimeOnly) {
    if($RuntimeOnly -and (!$Installed -or !$CheckOnly -or $Sizes)){throw 'Runtime scope is only for installed path checks.'}
    $work=Get-EccUpdateWork
    if ($work) {
        $phase=if($RuntimeOnly){'runtimePaths'}elseif($Sizes){'capacity'}elseif($CheckOnly){'paths'}elseif($Installed){'installed'}
            elseif($StageName -eq 'Verifying backup'){'backup'}
            elseif($StageName -eq 'Testing backup restore'){'rehearsalSource'}
            elseif($StageName -eq 'Checking restored files'){'rehearsal'}
            elseif($StageName -eq 'Checking rollback'){'rollback'}else{$WorkPhase}
        $pass=[pscustomobject]@{phase=$phase;files=0;dirs=0;hashed=0;hashedBytes=0L;elapsedMs=0L;complete=$false}
        $work.trees.Add($pass)
        $watch=[Diagnostics.Stopwatch]::StartNew()
    }
    try {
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
                # Before extraction only the prerequisite and verifier paths
                # are consumed. Admission and the snapshot still walk all data.
                if($RuntimeOnly -and $relative -notmatch '^(?:(?:Requirements|Modules|Desktop\\Host\\bin\\Portable)(?:\\.*)?|Desktop(?:\\Host(?:\\bin)?)?)$'){continue}
                if($work){$pass.dirs++}
                $pending.Push($path)
                "D $relative"
                continue
            }
            if($work){$pass.files++}
            if ($Sizes) {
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
                for ($retry=0;;$retry++) {
                    try {
                        if ($retry) { Assert-EccBackupPath $path }
                        if($work){
                            $length=0L
                            $digest=Get-EccBackupDigest $path ([ref]$length)
                            $pass.hashed++
                            $pass.hashedBytes+=$length
                        }else{$digest=Get-EccBackupDigest $path}
                        if ($retry) { $Io.Category='other' }
                        break
                    } catch {
                        if (!$Io) { throw }
                        $Io.Category=Get-EccBackupFileCategory $relative
                        if (!(Wait-EccBackupFile $Io $_.Exception $retry)) { throw }
                    }
                }
                "$digest $relative"
            }
        }
    }
    if($work){$pass.complete=$true}
    }finally{if($work){$pass.elapsedMs=$watch.ElapsedMilliseconds}}
}

function Copy-EccBackupTree([string[]]$Rows,[string]$Source,[string]$Target,[switch]$Restore,[switch]$Rehearse,[Collections.Generic.List[string]]$CreatedFiles,[hashtable]$Io,
    [switch]$ApplyPayload,[switch]$VerifyTreeAfterCopy,[long]$TotalBytes=-1) {
    if($ApplyPayload){$Restore=$true}
    $work=Get-EccUpdateWork
    $count=0
    $pulse=[Diagnostics.Stopwatch]::StartNew()
    $report=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    if($Rehearse){$step='Testing backup restore';$start=64;$span=4}
    elseif(!$Restore){$step='Creating backup';$start=25;$span=30}
    elseif(!$ApplyPayload -and $Source -like '*\Backups\EccUpdates\*'){
        $step='Restoring backup';$start=25;$span=70
        # A manual rollback copies selected application rows directly.
        $manual=!$Io
        if ($manual) {
            $parent=Get-Variable offlineTransactionId -ValueOnly -ErrorAction SilentlyContinue
            if($parent -isnot [string] -or $parent -cnotmatch '\A[a-f0-9]{32}\z'){$parent='none'}
            $Io=@{Tag="source=EccUpdateBackup.ps1 request=$([guid]::NewGuid().ToString('N')) parent=$parent action=Restore attempt=1";Retries=0}
        }
    }
    else{$step='Installing update';$start=70;$span=22}
    if($work){
        $phase=if($Rehearse){'rehearsal'}elseif(!$Restore){'backup'}elseif($step -eq 'Installing update'){'apply'}else{'restore'}
        $pass=[pscustomobject]@{phase=$phase;files=0;copied=0;copiedBytes=0L;replaced=0;added=0;unchanged=0;unchangedBytes=0L;verified=0;elapsedMs=0L;complete=$false}
        # One-based input row numbers identify mutations without copying
        # private file names or hashes into the diagnostic history.
        if($Restore -and !$Rehearse){
            $pass | Add-Member -NotePropertyName replacedRows -NotePropertyValue ([Collections.Generic.List[int]]::new())
            $pass | Add-Member -NotePropertyName addedRows -NotePropertyValue ([Collections.Generic.List[int]]::new())
        }
        $work.copies.Add($pass)
        $watch=[Diagnostics.Stopwatch]::StartNew()
        $processed=0L
        if($TotalBytes -lt 0 -and ($phase -ne 'restore' -or !$manual)){
            $origin=@{backup='installed';rehearsal='rehearsalSource';apply='payload';restore='rollback'}[$phase]
            for($i=$work.trees.Count-1;$i -ge 0;$i--){
                $tree=$work.trees[$i]
                if($tree.phase -eq $origin){
                    if($tree.complete -and $tree.files+$tree.dirs -eq $Rows.Count){$TotalBytes=$tree.hashedBytes}
                    break
                }
            }
        }
    }
    try {
    foreach ($row in $Rows) {
        $digest,$relative=$row.Split([char[]]' ',2)
        $count++
        if($report -and ($count -eq 1 -or $count -eq $Rows.Count -or $pulse.ElapsedMilliseconds -ge 160)){
            $pulse.Restart()
            $position=$start+[int]($span*($count-1)/$Rows.Count)
            $name=[IO.Path]::GetFileName($relative)
            $detail="Item $count of $($Rows.Count)"
            if($work -and $TotalBytes -ge 0){
                & $report $step $position 'Checking and copying files.' $name $detail $processed $TotalBytes
            }else{& $report $step $position 'Checking and copying files.' $name $detail}
        }
        $to=[IO.Path]::Combine($Target,$relative)
        if ($Restore) { Assert-EccBackupPath $to }
        if ($digest -eq 'D') {
            [void][IO.Directory]::CreateDirectory($to)
            continue
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($to))
        $from=[IO.Path]::Combine($Source,$relative)
        if($work){$pass.files++}
        if ($Rehearse) {
            # Never replace an existing entry in the supposedly empty probe.
            [IO.File]::Copy($from,$to,$false)
            $CreatedFiles.Add($to)
        } elseif ($Restore) {
            for ($retry=0;;$retry++) {
                $operation='read'
                try {
                    if ($retry) { Assert-EccBackupPath $to; Assert-EccBackupPath $from }
                    $exists=[IO.File]::Exists($to)
                    $length=0L
                    if ($exists -and (Get-EccBackupDigest $to ([ref]$length)) -ceq $digest) {
                        if($work){$pass.unchanged++;$pass.unchangedBytes+=$length;$pass.verified++}
                        break
                    }
                    # Publish only a verified copy, without writing through a hard link.
                    $operation='copy'
                    $temp=[IO.Path]::Combine([IO.Path]::GetDirectoryName($to),[IO.Path]::GetRandomFileName())
                    [IO.File]::Copy($from,$temp)
                    try {
                        if ((Get-EccBackupDigest $temp ([ref]$length)) -cne $digest) { throw 'Restore source changed.' }
                        if($work){$pass.copied++;$pass.copiedBytes+=$length}
                        $operation='replace'
                        if ($exists) { [IO.File]::Replace($temp,$to,[NullString]::Value) }
                        else { [IO.File]::Move($temp,$to) }
                        if($work){
                            if($exists){$pass.replaced++;$pass.replacedRows.Add($count)}
                            else{$pass.added++;$pass.addedRows.Add($count)}
                        }
                    } finally {
                        if ([IO.File]::Exists($temp)) {
                            # Copy inherits read-only attributes. Only clear them on our temporary copy.
                            Assert-EccBackupPath $temp
                            if ([IO.File]::GetAttributes($temp) -band [IO.FileAttributes]::ReadOnly) {
                                [IO.File]::SetAttributes($temp,[IO.FileAttributes]::Normal)
                            }
                            [IO.File]::Delete($temp)
                        }
                    }
                    $operation='verify'
                    if ((Get-EccBackupDigest $to) -cne $digest) { throw 'Backup copy verification failed.' }
                    if($work){$pass.verified++}
                    break
                } catch {
                    if (!$Io) { throw }
                    $Io.Category=Get-EccBackupFileCategory $relative
                    $Io.Operation=$operation
                    if (Wait-EccBackupFile $Io $_.Exception $retry) { continue }
                    if ($manual) {
                        $reason=Get-EccBackupFailureReason $_.Exception
                        throw "Portable backup Restore failed at line $($_.InvocationInfo.ScriptLineNumber). category=$($Io.Category) operation=$operation retries=$($Io.Retries) reason=$reason"
                    }
                    throw
                }
            }
            if ($retry) { $Io.Category='other'; $Io.Operation='validate' }
            if($work){$processed+=$length}
            continue
        } else { [IO.File]::Copy($from,$to) }
        if($work){
            $length=([IO.FileInfo]::new($to)).Length
            $pass.copied++;$pass.copiedBytes+=$length;$processed+=$length
        }
        # The transaction always reopens and hashes the entire snapshot and
        # probe against the original manifest before advancing. Standalone
        # callers still verify each copy here.
        if(!$VerifyTreeAfterCopy){
            if ((Get-EccBackupDigest $to) -cne $digest) { throw 'Backup copy verification failed.' }
            if($work){$pass.verified++}
        }
    }
    if($work -and $report -and $TotalBytes -gt 0 -and $processed -eq $TotalBytes){
        & $report $step ($start+$span) 'File processing finished.' '' $detail $processed $TotalBytes
    }
    if($work){$pass.complete=$true}
    }finally{if($work){$pass.elapsedMs=$watch.ElapsedMilliseconds}}
}

function Invoke-EccBackupOperation([ValidateSet('Create','Verify','Restore')][string]$Action,[string]$Root,[string]$Destination) {
    $ErrorActionPreference='Stop'
    $backupTimer=[Diagnostics.Stopwatch]::StartNew()
    # The enclosing transaction owns the parent. Never use the session token or a path as an ID.
    $parent=Get-Variable offlineTransactionId -ValueOnly -ErrorAction SilentlyContinue
    if($parent -isnot [string] -or $parent -cnotmatch '\A[a-f0-9]{32}\z'){$parent='none'}
    $tag="source=EccUpdateBackup.ps1 request=$([guid]::NewGuid().ToString('N')) parent=$parent action=$Action attempt=1"
    $io=@{Tag=$tag;Category='other';Operation='validate';Retries=0}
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
            Copy-EccBackupTree $original $base $files -VerifyTreeAfterCopy
            [IO.File]::WriteAllLines($manifest,$original)
        }
        $stage='verify-snapshot'
        $io.Operation='verify'
        Assert-EccBackupPath $files
        Assert-EccBackupPath $manifest
        if($report){
            if($Action -eq 'Create'){& $report 'Verifying backup' 56 'Comparing the backup against the original files.'}
            else{& $report 'Checking rollback' 20 'Verifying the previous installation before restoring files.'}
        }
        if($Action -eq 'Create'){
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Verifying backup' -StagePercent 56 -Expected @($original -notmatch '^D ').Count)
        }else{
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Checking rollback' -StagePercent 20 -Io $io)
        }
        [Array]::Sort($rows,[StringComparer]::Ordinal)
        $io.Category='manifest'
        if (!($rows -match '^[A-F0-9]{64} ') -or
            ![string]::Equals(($rows -join [char]10),([IO.File]::ReadAllLines($manifest) -join [char]10),[StringComparison]::Ordinal)) {
            throw 'Backup inventory mismatch.'
        }
        if ($Action -eq 'Restore') {
            $stage='restore-snapshot'
            $io.Category='other'
            $io.Operation='validate'
            # Check for links and developer markers before any writes.
            Get-EccBackupTree $base -Installed -CheckOnly | Out-Null
            Copy-EccBackupTree $rows $files $base -Restore -Io $io
        }
        $result='verified'
        Write-Verbose "[CONTEXT] $Action completed and the portable backup passed verification. $tag stage=$stage"
    } catch {
        $reason=Get-EccBackupFailureReason $_.Exception
        if($reason -eq 'cancelled'){$result='cancelled'}
        $detail="category=$($io.Category) operation=$($io.Operation) retries=$($io.Retries) reason=$reason"
        $next=if($reason -eq 'inventory-mismatch'){'Backup files differ from Manifest.txt. Keep ECC closed and compare the snapshot with a known good copy before recovery.'}
            elseif($reason -eq 'file-in-use'){'Close the application holding the file and verify the backup before recovery.'}
            else{'Keep ECC closed. Check the backup folder permissions and verify Manifest.txt before recovery.'}
        Write-Verbose "[ERROR] Backup $Action $result. $tag stage=$stage $detail. $next"
        Write-Verbose "[CONTEXT] $tag stage=$stage result=$result. No further retries. Treat any partial copy as unverified."
        throw "Portable backup $Action failed at line $($_.InvocationInfo.ScriptLineNumber). $detail"
    } finally { Write-Verbose "[PERF] Backup $Action elapsed_ms=$($backupTimer.ElapsedMilliseconds) $tag stage=$stage result=$result queueMs=0 retries=$($io.Retries) skipped=0" }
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
