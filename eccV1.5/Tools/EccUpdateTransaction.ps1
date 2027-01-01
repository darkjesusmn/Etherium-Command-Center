#requires -Version 5.1
# Internal offline worker. Only the host may supply the verified apply and health
# callbacks, after session shutdown. No serialized commands or input from the web.
. "$PSScriptRoot\EccUpdateBackup.ps1"

# Compare user data in memory only. Profiles, configuration and arbitrary
# server content must never be copied to an application rollback folder.
function Get-EccUpdateUserData([string]$Base) {
    foreach($name in 'Config','Profiles'){
        Assert-EccBackupPath "$Base\$name"
        if (![IO.Directory]::Exists("$Base\$name")){continue}
        "D $name"
        [string[]]$rows=@(Get-EccBackupTree "$Base\$name" -WorkPhase userData)
        [Array]::Sort($rows,[StringComparer]::Ordinal)
        $rows
    }
}

function Assert-EccUserData([string]$Base) {
    $actual=@(Get-EccUpdateUserData $Base)
    if (![string]::Equals(($actual -join "`n"),($userDataBeforeUpdate -join "`n"),[StringComparison]::Ordinal)){
        throw 'Settings or profiles changed during startup.'
    }
}

function Write-EccPendingRecord([string]$Work,[string]$Record) {
    $temp="$Work\$([guid]::NewGuid().ToString('N')).tmp"
    $stream=[IO.File]::Open($temp,'CreateNew','Write','None')
    try {
        try {
            $data=[Text.Encoding]::ASCII.GetBytes($Record)
            $stream.Write($data,0,$data.Length)
            $stream.Flush($true)
        } finally { $stream.Dispose() }
        [IO.File]::Move($temp,"$Work\Pending.txt")
    } finally {
        if([IO.File]::Exists($temp)){Assert-EccBackupPath $temp;[IO.File]::Delete($temp)}
    }
}

function Assert-EccTransactionRecord([string]$Path,[string]$Expected) {
    Assert-EccBackupPath $Path
    if(![IO.File]::Exists($Path) -or ([IO.FileInfo]::new($Path)).Length -gt 128 -or
       ![string]::Equals([IO.File]::ReadAllText($Path),$Expected,[StringComparison]::Ordinal)){
        throw 'Recovery scope is unclear.'
    }
}

function Assert-EccRecoveryClaim([string]$Pending,[string]$Record,[string]$Snapshot,[string]$IdDigest){
    Assert-EccTransactionRecord $Pending $Record
    foreach($name in 'Manual.txt','Automatic.txt','Committed.txt','RolledBack.txt'){
        $marker="$Snapshot\$name"
        Assert-EccBackupPath $marker
        if([IO.Directory]::Exists($marker)){throw 'Recovery scope is unclear.'}
    }
    # The consumed marker must block replay before the first replacement.
    if([IO.File]::Exists("$Snapshot\RolledBack.txt")){throw 'Recovery scope is unclear.'}
    $manual="$Snapshot\Manual.txt"
    $automatic="$Snapshot\Automatic.txt"
    $commit="$Snapshot\Committed.txt"
    if($Record.StartsWith('rollback ',[StringComparison]::Ordinal)){
        # The commit becomes Manual.txt only after validation and before copying.
        if([IO.File]::Exists($commit)){
            if([IO.File]::Exists($manual)){throw 'Recovery scope is unclear.'}
            Assert-EccTransactionRecord $commit $IdDigest
            if([IO.File]::Exists($automatic)){Assert-EccTransactionRecord $automatic $IdDigest}
            return 'commit'
        }
        if([IO.File]::Exists($automatic)){throw 'Recovery scope is unclear.'}
        Assert-EccTransactionRecord $manual $IdDigest
        return 'manual'
    }
    if([IO.File]::Exists($commit)){throw 'Recovery scope is unclear.'}
    if([IO.File]::Exists($manual)){
        # Legacy workers moved the commit to Pending.txt with an empty manual marker.
        if([IO.File]::Exists($automatic)){throw 'Recovery scope is unclear.'}
        if(([IO.FileInfo]::new($manual)).Length){Assert-EccTransactionRecord $manual $IdDigest}
        return 'manual'
    }
    Assert-EccTransactionRecord $automatic $IdDigest
    return 'automatic'
}

# Reopen the exact manifest after callbacks. Historical snapshots can contain
# unrelated rows. The backup module intersects them with the installed inventory.
function Get-EccTransactionRows([string]$Base,[string]$Snapshot,[string]$Digest){
    $manifest="$Snapshot\Manifest.txt"
    Assert-EccBackupPath $manifest
    $stream=[IO.File]::OpenRead($manifest)
    try{
        if((Get-EccBackupDigest $manifest) -cne $Digest){throw 'Backup inventory changed.'}
        Get-EccSnapshotRows -Rows ([IO.File]::ReadAllLines($manifest)) -Base $Base -Files "$Snapshot\Files"
    }finally{$stream.Dispose()}
}

function Assert-EccRecoverySpace([string]$Base,[string]$Snapshot,[string]$Digest,$Drive){
    [long]$needed=128MB
    foreach($line in Get-EccTransactionRows $Base $Snapshot $Digest){
        $needed+=4096L
        if($line.StartsWith('D ')){continue}
        $file=[IO.Path]::Combine("$Snapshot\Files",$line.Substring(65))
        Assert-EccBackupPath $file
        $needed+=[IO.FileInfo]::new($file).Length
    }
    if($Drive.AvailableFreeSpace -lt $needed){throw 'Insufficient space for application recovery.'}
}

# The offline base can lack one module that is present in the signed payload.
# Keep the existing Pending/Committed formats. Bind proof of this addition to
# the specific snapshot and package bytes, outside the tree replayed on restore.
function Test-EccReaderAddition([string]$Base,[string]$Snapshot,[string]$ManifestDigest){
    $relative='Modules\PerformanceCounterReader.cs'
    if([IO.File]::Exists("$Snapshot\Files\$relative") -or
       $relative -notin @(Get-EccApplicationPaths "$Snapshot\Files")){return $false}
    $target="$Base\$relative"
    Assert-EccBackupPath $target
    if([IO.Directory]::Exists($target)){throw 'Recovery scope is unclear.'}
    if(![IO.File]::Exists($target)){return $false}
    $proof="$Snapshot\AddedReader.txt"
    Assert-EccBackupPath $proof
    $id=[IO.Path]::GetFileName($Snapshot)
    if(![IO.File]::Exists($proof) -or ([IO.FileInfo]$proof).Length -ne 162 -or
       [IO.File]::ReadAllText($proof) -cne "$id $ManifestDigest $(Get-EccBackupDigest $target)"){
        throw 'Recovery scope is unclear.'
    }
    return $true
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
function Test-EccScratchRestore([string]$Snapshot,[string]$Digest,[string]$Base){
    $scratch="$Snapshot\Probe"
    $files="$Snapshot\Files"
    Assert-EccBackupPath $scratch
    Assert-EccBackupPath $files
    if(Test-Path -LiteralPath $scratch){throw 'Scratch folder already exists.'}
    [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Testing backup restore' -StagePercent 64)
    [Array]::Sort($rows,[StringComparer]::Ordinal)
    [string[]]$authorized=@(Get-EccTransactionRows $Base $Snapshot $Digest)
    [Array]::Sort($authorized,[StringComparer]::Ordinal)
    if(![string]::Equals(($rows -join "`n"),($authorized -join "`n"),[StringComparison]::Ordinal)){
        throw 'Backup inventory changed.'
    }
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
        [Parameter(ParameterSetName='Apply')][ValidatePattern('\A[A-F0-9]{64}\z')][string]$VerifiedReaderDigest,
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
        Assert-EccToolRoot $base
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
            Assert-EccSnapshotScope $base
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
            if((Test-Path -LiteralPath "$folder\RolledBack.txt") -or (Test-Path -LiteralPath "$folder\Manual.txt")){
                throw 'Recovery scope is unclear.'
            }
            Test-EccUpdateBackup $folder
            Assert-EccRecoverySpace $base $folder $commitRecord.Substring(33) $drive
            $null=Test-EccReaderAddition $base $folder ($commitRecord.Substring(33))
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
            if($Rollback -and $record -cne "rollback $commitRecord"){throw 'Recovery scope is unclear.'}
        } else {
            $stage='prepare-backup'
            if (Test-Path -LiteralPath $pending) { throw 'Recover the previous interrupted update first.' }
            $id=[guid]::NewGuid().ToString('N')
            $destination="$work\$id"
            [long]$needed=$RequiredBytes+128MB
            foreach ($line in Get-EccBackupTree $base -Installed -Sizes) {
                if ($line -is [long]) { $needed+=2*($line+4096) }
                else { $needed+=8192 }
            }
            if ($drive.AvailableFreeSpace -lt $needed) { throw 'Insufficient space for backup and update.' }
            $stage='preflight-writes'
            Write-Verbose "[DEBUG] Checking exclusive file access and replacement rights before backup. $tag stage=$stage"
            $targets=@(Get-EccApplicationPaths $base)
            if($VerifiedTargets -and (Compare-Object $targets $VerifiedTargets -CaseSensitive)){throw 'Installed application inventory changed.'}
            Test-EccUpdateWrites $base $targets
            $stage='prepare-backup'
            New-EccUpdateBackup -Root $base -Destination $destination
            if ($PreviousVersion){[IO.File]::WriteAllText("$destination\Previous.txt",$PreviousVersion)}
            $digest=Get-EccBackupDigest "$destination\Manifest.txt"
            $stage='scratch-restore'
            Write-Verbose "[CONTEXT] Restoring a temporary copy to prove recovery before changing ECC. $tag stage=$stage"
            $restoreClock=[Diagnostics.Stopwatch]::StartNew()
            Test-EccScratchRestore $destination $digest $base
            $userDataBeforeUpdate=@(Get-EccUpdateUserData $base)
            Assert-EccSnapshotScope $base
            Write-Verbose "[PERF] Scratch restore verified. elapsed_ms=$($restoreClock.ElapsedMilliseconds) $tag stage=$stage"
            $stage='write-pending'
            $reader='Modules\PerformanceCounterReader.cs'
            if($reader -in $targets -and ![IO.File]::Exists("$destination\Files\$reader")){
                Assert-EccBackupPath "$base\$reader"
                if(!$VerifiedReaderDigest -or !$VerifiedTargets -or (Test-Path -LiteralPath "$base\$reader")){
                    throw 'Cannot verify the new application module.'
                }
                $proof="$destination\AddedReader.txt"
                Assert-EccBackupPath $proof
                $stream=[IO.File]::Open($proof,'CreateNew','Write','None')
                try{
                    $data=[Text.Encoding]::ASCII.GetBytes("$id $digest $VerifiedReaderDigest")
                    $stream.Write($data,0,$data.Length)
                    $stream.Flush($true)
                }finally{$stream.Dispose()}
            }
            Assert-EccBackupPath "$destination\Automatic.txt"
            [IO.File]::WriteAllText("$destination\Automatic.txt","$id $digest")
            $record="$id $digest"
            Write-EccPendingRecord $work $record
            try {
                $stage='apply'
                Write-Verbose "[CONTEXT] ECC backup verified. Waiting for application health confirmation. $tag stage=$stage"
                $null=& $ApplyVerified
                $stage='confirm-health'
                $health=@(& $ConfirmHealth $destination)
                if ($health.Count -ne 1 -or $health[0] -isnot [bool] -or !$health[0]) { throw 'Health unconfirmed.' }
                Assert-EccUserData $base
                Test-EccUpdateBackup $destination
                if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
                if((Assert-EccRecoveryClaim $pending $record $destination $record) -ne 'automatic'){throw 'Recovery scope is unclear.'}
                [IO.File]::Move($pending,"$destination\Committed.txt")
                $result='committed'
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
        Assert-EccSnapshotScope $base
        if(Get-Variable EccProgressCallback -Scope Script -ErrorAction SilentlyContinue){
            & $script:EccProgressCallback 'Preparing rollback' 10 'Checking the recovery record and waiting for ECC to close.'
        }
        Assert-EccBackupPath "$destination\Manifest.txt"
        if ((Get-EccBackupDigest "$destination\Manifest.txt") -cne $digest) { throw 'Backup inventory changed.' }
        $stage='verify-scope'
        $claim=Assert-EccRecoveryClaim $pending $record $destination "$id $digest"
        $stage='before-restore'
        if ($BeforeRestore){$null=& $BeforeRestore}
        Assert-EccSnapshotScope $base
        if((Assert-EccRecoveryClaim $pending $record $destination "$id $digest") -ne $claim){throw 'Recovery scope is unclear.'}
        Assert-EccRecoverySpace $base $destination $digest $drive
        $removeReader=Test-EccReaderAddition $base $destination $digest
        $stage='restore-files'
        if ($claim -ne 'automatic'){
            Assert-EccSnapshotScope $base
            Write-Verbose "[CONTEXT] Restoring application files only. Profiles and settings will be kept. $tag stage=$stage"
            Test-EccUpdateBackup $destination
            if($claim -eq 'commit'){
                if((Assert-EccRecoveryClaim $pending $record $destination "$id $digest") -ne $claim){throw 'Recovery scope is unclear.'}
                [IO.File]::Delete("$destination\Automatic.txt")
                [IO.File]::Move("$destination\Committed.txt","$destination\Manual.txt")
            }
            $paths=@(Get-EccApplicationPaths "$destination\Files")
            # Manual rollback rows use the retained application inventory
            # order. Never enumerate unrelated local catalogs to size them.
            $lookup=@{}
            foreach($line in Get-EccTransactionRows $base $destination $digest){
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
        # Recheck after the potentially long restore. A missing legacy receipt,
        # changed file or redirected target never grants permission to move it.
        if ($removeReader) {
            Assert-EccSnapshotScope $base
            if(!(Test-EccReaderAddition $base $destination $digest)){throw 'Recovery scope is unclear.'}
            $added='Modules\PerformanceCounterReader.cs'
            Assert-EccBackupPath "$base\$added"
            [IO.File]::Move("$base\$added","$destination\Added-$([guid]::NewGuid().ToString('N')).cs")
            $metrics=Get-EccUpdateWork
            if($metrics){$metrics.deletedFiles++}
        }
        Assert-EccTransactionRecord $pending $record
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
            elseif($_.Exception.Message -eq 'Insufficient space for application recovery.'){'Keep the backup and any Pending.txt intact. Free space on the ECC drive before retrying.'}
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
