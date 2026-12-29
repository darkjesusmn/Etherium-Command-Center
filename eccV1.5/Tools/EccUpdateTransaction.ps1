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
        [string[]]$actual=@(Get-EccBackupTree "$Base\$name" -WorkPhase userData)
        [string[]]$expected=@(Get-EccBackupTree "$Snapshot\Files\$name" -WorkPhase snapshotData)
        [Array]::Sort($actual,[StringComparer]::Ordinal)
        [Array]::Sort($expected,[StringComparer]::Ordinal)
        if (![string]::Equals(($actual -join "`n"),($expected -join "`n"),[StringComparison]::Ordinal)){
            throw 'Settings or profiles changed during startup.'
        }
    }
}

function Write-EccPendingRecord([string]$Work,[string]$Record) {
    $temp="$Work\$([guid]::NewGuid().ToString('N')).tmp"
    $stream=[IO.File]::Open($temp,'CreateNew','Write','None')
    try {
        $data=[Text.Encoding]::ASCII.GetBytes($Record)
        $stream.Write($data,0,$data.Length)
        $stream.Flush($true)
    } finally { $stream.Dispose() }
    [IO.File]::Move($temp,"$Work\Pending.txt")
}

# The running worker has verified these application paths. Probe the exact
# parent directories without truncating a file or following a junction.
function Test-EccUpdateWrites([string]$Base,[string[]]$Paths,[switch]$Restoring) {
    $tested=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($entry in $Paths){
        $target=Join-Path $Base $entry
        Assert-EccBackupPath $target
        if([IO.File]::Exists($target)){
            if([IO.File]::GetAttributes($target) -band [IO.FileAttributes]::ReadOnly){throw 'Update target is read-only.'}
            [IO.File]::Open($target,'Open','ReadWrite','None').Dispose()
        }elseif((!$Restoring -and $entry -ne 'Modules\PerformanceCounterReader.cs') -or [IO.Directory]::Exists($target)){
            throw 'Installed application is incomplete.'
        }
        $parent=[IO.Path]::GetDirectoryName($target)
        # Rollback recreates missing files and folders from a verified snapshot.
        while($Restoring -and ![IO.Directory]::Exists($parent)){
            if($parent -eq $Base -or [IO.File]::Exists($parent)){throw 'Invalid rollback destination.'}
            $parent=[IO.Path]::GetDirectoryName($parent)
        }
        if(!$tested.Add($parent)){continue}
        $a=Join-Path $parent ([IO.Path]::GetRandomFileName())
        $b=Join-Path $parent ([IO.Path]::GetRandomFileName())
        [IO.File]::Open($a,'CreateNew','Write','None').Dispose()
        try{
            [IO.File]::Open($b,'CreateNew','Write','None').Dispose()
            try{[IO.File]::Replace($a,$b,[NullString]::Value)}
            finally{[IO.File]::Delete($b)}
        }finally{[IO.File]::Delete($a)}
    }
}

# Restore from the snapshot, then independently enumerate and hash the result.
# Only paths obtained from walking the snapshot can be copied or cleaned up.
function Test-EccScratchRestore([string]$Snapshot,[string]$Digest){
    $scratch="$Snapshot\Probe"
    $files="$Snapshot\Files"
    Assert-EccBackupPath $scratch
    Assert-EccBackupPath $files
    if(Test-Path -LiteralPath $scratch){throw 'Scratch folder already exists.'}
    [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Testing backup restore' -StagePercent 64)
    [Array]::Sort($rows,[StringComparer]::Ordinal)
    $manifest="$Snapshot\Manifest.txt"
    if(($rows -join "`n") -cne ([IO.File]::ReadAllLines($manifest) -join "`n") -or
       (Get-EccBackupDigest $manifest) -cne $Digest){throw 'Backup inventory changed.'}
    # Moving our own empty directory claims the destination atomically. A
    # concurrent creator must never cause us to adopt an unrelated Probe.
    $created=[Collections.Generic.List[string]]::new()
    $empty="$Snapshot\probe-$([guid]::NewGuid().ToString('N'))"
    [void][IO.Directory]::CreateDirectory($empty)
    try{[IO.Directory]::Move($empty,$scratch)}
    catch{[IO.Directory]::Delete($empty);throw}
    try{
        Copy-EccBackupTree $rows $files $scratch -Restore -Rehearse -CreatedFiles $created -VerifyTreeAfterCopy
        [string[]]$actual=@(Get-EccBackupTree $scratch -StageName 'Checking restored files' -StagePercent 69)
        [Array]::Sort($actual,[StringComparer]::Ordinal)
        if(![string]::Equals(($actual -join "`n"),($rows -join "`n"),[StringComparison]::Ordinal)){
            throw 'Scratch restore differs from the backup.'
        }
    }finally{
        # Remove only the known probe files, then empty directories deepest first.
        foreach($path in $created){
            Assert-EccBackupPath $path
            if([IO.File]::Exists($path)){
                if([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReadOnly){
                    [IO.File]::SetAttributes($path,[IO.FileAttributes]::Normal)
                }
                [IO.File]::Delete($path)
            }
        }
        for($i=$rows.Count-1;$i -ge 0;$i--){
            if(!$rows[$i].StartsWith('D ')){continue}
            $path=[IO.Path]::Combine($scratch,$rows[$i].Substring(2))
            Assert-EccBackupPath $path
            if([IO.Directory]::Exists($path)){[IO.Directory]::Delete($path)}
        }
        [IO.Directory]::Delete($scratch)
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
        [Parameter(ParameterSetName='Apply')][string]$PreviousVersion,
        [Parameter(ParameterSetName='Apply')][ValidateNotNullOrEmpty()][string[]]$VerifiedTargets,
        [ValidatePattern('\A[a-f0-9]{32}\z')][string]$ParentRequest
    )
    $ErrorActionPreference='Stop'
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $offlineTransactionId=[guid]::NewGuid().ToString('N')
    $script:EccBackupRetries=0
    $parent=if($ParentRequest){$ParentRequest}else{'none'}
    $tag="source=EccUpdateTransaction.ps1 request=$offlineTransactionId parent=$parent action=$($PSCmdlet.ParameterSetName) attempt=1"
    $stage='admission'
    $result='failed'
    $lock=$null
    try {
        Write-Verbose "[DEBUG] Checking offline installation. $tag stage=$stage"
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
        Write-Verbose "[DEBUG] Acquired the offline update lock. $tag stage=$stage"
        if ($Rollback) {
            $stage='validate-rollback'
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
            $commitRecord="$($last.Directory.Name) $(Get-EccBackupDigest "$folder\Manifest.txt")"
            if ($last.Length -gt 128 -or [IO.File]::ReadAllText($last.FullName) -cne $commitRecord){throw 'Invalid commit.'}
            Test-EccUpdateBackup $folder
            $rollbackPaths=@(Get-EccApplicationPaths "$folder\Files")
            $stage='preflight-writes'
            Test-EccUpdateWrites $base $rollbackPaths -Restoring
            $stage='validate-rollback'
            # Make scope part of the durable pointer before retiring the commit.
            # Older installed recovery tools reject this format rather than
            # treating a missing Manual.txt as permission to overwrite profiles.
            Write-EccPendingRecord $work "rollback $commitRecord"
        }
        if ($Recover -or $Rollback) {
            $stage='validate-pending'
            if (![IO.File]::Exists($pending)) {
                $result='no-pending-update'
                Write-Verbose "[CONTEXT] No recovery record. No files restored. $tag stage=$stage"
                return
            }
            if (([IO.FileInfo]$pending).Length -gt 128) { throw 'Invalid recovery record.' }
            $record=[IO.File]::ReadAllText($pending)
            if ($record -cnotmatch '\A(?:rollback )?([0-9a-f]{32}) ([A-F0-9]{64})\z') { throw 'Invalid recovery record.' }
            $id=$Matches[1]
            $digest=$Matches[2]
            $destination="$work\$id"
            $applicationOnly=$record.StartsWith('rollback ')
            if($Rollback -and !$applicationOnly){throw 'Recovery scope is unclear.'}
        } else {
            $stage='prepare-backup'
            if (Test-Path -LiteralPath $pending) { throw 'Recover the previous interrupted update first.' }
            $id=[guid]::NewGuid().ToString('N')
            $destination="$work\$id"
            [long]$needed=$RequiredBytes+64MB
            foreach ($line in Get-EccBackupTree $base -Installed -Sizes) {
                if ($line -is [long]) { $needed+=2*($line+4096) }
                else { $needed+=8192 }
            }
            if ($drive.AvailableFreeSpace -lt $needed) { throw 'Insufficient space for backup and update.' }
            $stage='preflight-writes'
            Write-Verbose "[DEBUG] Checking exclusive file access and replacement rights before backup. $tag stage=$stage"
            if($VerifiedTargets -or [IO.File]::Exists("$base\Desktop\Host\Ecc.UpdateFiles.txt")){
                $targets=@(Get-EccApplicationPaths $base)
                if($VerifiedTargets -and (Compare-Object $targets $VerifiedTargets -CaseSensitive)){throw 'Installed application inventory changed.'}
                Test-EccUpdateWrites $base $targets
            }
            $stage='prepare-backup'
            New-EccUpdateBackup -Root $base -Destination $destination
            if ($PreviousVersion){[IO.File]::WriteAllText("$destination\Previous.txt",$PreviousVersion)}
            $digest=Get-EccBackupDigest "$destination\Manifest.txt"
            $stage='scratch-restore'
            Write-Verbose "[CONTEXT] Restoring a temporary copy to prove recovery before changing ECC. $tag stage=$stage"
            $restoreClock=[Diagnostics.Stopwatch]::StartNew()
            Test-EccScratchRestore $destination $digest
            Write-Verbose "[PERF] Scratch restore verified. elapsed_ms=$($restoreClock.ElapsedMilliseconds) $tag stage=$stage"
            $stage='write-pending'
            $applicationOnly=$false
            Assert-EccBackupPath "$destination\Automatic.txt"
            [IO.File]::WriteAllText("$destination\Automatic.txt","$id $digest")
            Write-EccPendingRecord $work "$id $digest"
            try {
                $stage='apply'
                Write-Verbose "[CONTEXT] Full backup verified. Waiting for application health confirmation. $tag stage=$stage"
                $null=& $ApplyVerified
                $stage='confirm-health'
                $health=@(& $ConfirmHealth $destination)
                if ($health.Count -ne 1 -or $health[0] -isnot [bool] -or !$health[0]) { throw 'Health unconfirmed.' }
                if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
                [IO.File]::Move($pending,"$destination\Committed.txt")
                $result='committed'
                # A completed install no longer authorizes a full restore.
                # Never undo a durable commit if housekeeping fails.
                try{[IO.File]::Delete("$destination\Automatic.txt")}
                catch{Write-Verbose "[ERROR] Update committed. Could not retire the automatic restore marker. Check backup permissions before rollback. $tag stage=$stage"}
                Write-Verbose "[CONTEXT] Startup health confirmed. Previous version retained. $tag stage=$stage"
                return
            } catch {
                if(Get-Variable healthReason -Scope Script -ErrorAction SilentlyContinue){
                    if(!$script:healthReason){
                        $script:healthReason=switch -Exact ($_.Exception.Message){
                            'Settings or profiles changed during startup.' {'settings-or-profiles-changed'}
                            'Backup inventory changed.' {'backup-inventory-changed'}
                            'Health unconfirmed.' {'health-unconfirmed'}
                            default {'install-or-health-check-failed'}
                        }
                    }
                }
                # The restore may itself be interrupted. Report one error after its outcome is known.
                $rejection=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{"$stage-failed"}
                Write-Verbose "[CONTEXT] Update rejected. Checking backup before restore. $tag stage=$stage reason=$rejection"
            }
        }
        $stage='verify-manifest'
        if(Get-Variable EccProgressCallback -Scope Script -ErrorAction SilentlyContinue){
            & $script:EccProgressCallback 'Preparing rollback' 10 'Checking the recovery record and waiting for ECC to close.'
        }
        Assert-EccBackupPath "$destination\Manifest.txt"
        if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
        $stage='verify-scope'
        foreach($name in 'Manual.txt','Automatic.txt','Committed.txt'){
            Assert-EccBackupPath "$destination\$name"
        }
        $manual="$destination\Manual.txt"
        $automatic="$destination\Automatic.txt"
        $commit="$destination\Committed.txt"
        if($applicationOnly){
            # Resume safely if interrupted between publishing Pending.txt and
            # consuming Committed.txt. Never rely on Manual.txt for new records.
            if([IO.File]::Exists($commit)){
                if(([IO.FileInfo]$commit).Length -gt 128 -or [IO.File]::ReadAllText($commit) -cne "$id $digest"){throw 'Invalid commit.'}
                [IO.File]::Delete($automatic)
                [IO.File]::Move($commit,$manual)
            }
        }elseif([IO.File]::Exists($manual)){
            $applicationOnly=$true
        }elseif([IO.File]::Exists($commit) -or ![IO.File]::Exists($automatic) -or
             ([IO.FileInfo]$automatic).Length -gt 128 -or [IO.File]::ReadAllText($automatic) -cne "$id $digest"){
            throw 'Recovery scope is unclear.'
        }
        $stage='before-restore'
        if ($BeforeRestore){$null=& $BeforeRestore}
        $stage='restore-files'
        if ($applicationOnly){
            Write-Verbose "[CONTEXT] Restoring application files only. Profiles and settings will be kept. $tag stage=$stage"
            Test-EccUpdateBackup $destination
            $paths=@(Get-EccApplicationPaths "$destination\Files")
            # Manual rollback rows use the retained application inventory
            # order. Never enumerate unrelated local catalogs to size them.
            $lookup=@{}
            foreach($line in [IO.File]::ReadAllLines("$destination\Manifest.txt")){
                if(!$line.StartsWith('D ') -and $paths -ccontains $line.Substring(65)){$lookup[$line.Substring(65)]=$line}
            }
            $totalBytes=0L
            $rows=@(foreach($path in $paths){
                if($lookup.ContainsKey($path)){
                    $totalBytes+=([IO.FileInfo]::new("$destination\Files\$path")).Length
                    $lookup[$path]
                }
            })
            Copy-EccBackupTree $rows "$destination\Files" $base -Restore -TotalBytes $totalBytes
        } else {
            Restore-EccUpdateBackup -Root $base -Destination $destination
        }
        # Only new application-owned path in the current transition from the offline base.
        $added='Modules\PerformanceCounterReader.cs'
        if (![IO.File]::Exists("$destination\Files\$added") -and [IO.File]::Exists("$base\$added")) {
            Assert-EccBackupPath "$base\$added"
            [IO.File]::Move("$base\$added","$destination\Added-$([guid]::NewGuid().ToString('N')).cs")
            $metrics=Get-EccUpdateWork
            if($metrics){$metrics.deletedFiles++}
        }
        [IO.File]::Move($pending,"$destination\RolledBack.txt")
        $result='restored'
        Write-Verbose "[CONTEXT] Restored the verified backup. No automatic retry scheduled. $tag stage=$stage"
        if (!$Recover -and !$Rollback) { throw 'Update rejected. Previous files restored.' }
    } catch {
        $remedy=if($result -eq 'restored'){"reason=$rejection. Previous files restored. Verify the previous version opens before another update."}
            elseif($_.Exception.Message -eq 'Recovery scope is unclear.'){'Recovery scope is unclear. Keep Pending.txt and the backup intact. Verify the intended recovery before restoring files.'}
            elseif($_.Exception.Message -eq 'Invalid recovery record.'){'Pending.txt has invalid metadata. Keep ECC closed and compare the record with a known good backup.'}
            elseif($_.Exception.Message -eq 'Backup inventory changed.' -or $_.Exception.Message -like 'Portable backup * reason=inventory-mismatch'){'Snapshot verification failed. Keep ECC closed and compare Manifest.txt with a known good backup.'}
            elseif($stage -eq 'preflight-writes'){'Cannot replace an application file. Close other copies of ECC, check read-only attributes and grant Modify access to the installation before retrying.'}
            elseif($stage -eq 'scratch-restore'){'The backup could not be restored and verified in a temporary folder. No application files changed. Check free space, file access and the snapshot before retrying.'}
            elseif($_.Exception.Message -eq 'Insufficient space for backup and update.'){'Free space for the update, the full backup and a temporary restore copy before retrying.'}
            elseif($stage -eq 'before-restore'){'Restore could not start. Keep Pending.txt, close ECC and run Tools\Recover-EccUpdate.ps1.'}
            else{'Check update history and Pending.txt before starting ECC. Verify the backup before retrying.'}
        Write-Verbose "[ERROR] Offline transaction stopped. $tag stage=$stage result=$result. $remedy"
        Write-Verbose "[CONTEXT] $tag stage=$stage result=$result. No automatic retry scheduled."
        throw
    } finally {
        if ($lock) { $lock.Dispose() }
        Write-Verbose "[PERF] Offline transaction elapsed_ms=$($clock.ElapsedMilliseconds) $tag stage=$stage result=$result queueMs=0 retries=$script:EccBackupRetries skipped=0"
    }
}
