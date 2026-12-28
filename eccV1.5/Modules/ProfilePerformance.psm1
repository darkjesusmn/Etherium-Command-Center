Import-Module (Join-Path $PSScriptRoot PerformanceHistory.psm1)
Import-Module (Join-Path $PSScriptRoot PriorityDescendants.psm1) -ErrorAction Stop

function New-EccProfileCollectorState {
    @{Profiles=@{};Session=[guid]::NewGuid().ToString('N');Warnings=@{};LogicalProcessors=[Environment]::ProcessorCount}
}
Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)
function _GetEccProfileRoots {
    param([hashtable]$SharedState)
    # Copy only identity fields while the dictionaries are locked. Never retain
    # profile documents or Process objects in the telemetry bookkeeping.
    $prefixes=@()
    if($SharedState.Profiles){[Threading.Monitor]::Enter($SharedState.Profiles.SyncRoot);try{$prefixes=@($SharedState.Profiles.Keys)}finally{[Threading.Monitor]::Exit($SharedState.Profiles.SyncRoot)}}
    $roots=@{}
    foreach($prefix in $prefixes){$roots[[string]$prefix]=[Collections.Generic.List[object]]::new()}
    foreach($kind in @('RunningServers','FikaHeadlessManagers')){
        $entries=$SharedState[$kind]
        if(-not $entries){continue}
        [Threading.Monitor]::Enter($entries.SyncRoot)
        try{
            foreach($prefix in @($entries.Keys)){
                $key=[string]$prefix
                if(-not $roots.ContainsKey($key)){$roots[$key]=[Collections.Generic.List[object]]::new()}
                $entry=$entries[$prefix];$ticks=0L
                # StartTime may be launch wall time (not actual creation time), notably
                # for Fika/wrapper reconciliation. Reject that fallback for PID reuse safety.
                if($entry.Process){try{$ticks=$entry.Process.StartTime.ToUniversalTime().Ticks}catch{}}
                if($ticks -eq 0 -and $kind -eq 'RunningServers' -and $entry.StartTime){$ticks=([datetime]$entry.StartTime).ToUniversalTime().Ticks}
                $ticks=$ticks-($ticks % 10L) # CIM creation dates have microsecond precision.
                $roots[$key].Add([pscustomobject]@{Pid=[int]$entry.Pid;StartedUtc=$ticks;Kind=$kind})
            }
        }finally{[Threading.Monitor]::Exit($entries.SyncRoot)}
    }
    return $roots
}
function _ReadEccProfileTopology {
    # One topology/counter enumeration for all profiles. Win32_Process creation,
    # CPU (100ns), working-set/private bytes and cumulative I/O are numeric copies.
    @(Get-CimInstance -ClassName Win32_Process -Property ProcessId,ParentProcessId,CreationDate,KernelModeTime,UserModeTime,WorkingSetSize,PrivatePageCount,ReadTransferCount,WriteTransferCount -ErrorAction Stop|ForEach-Object {
        $ticks=if($_.CreationDate){([datetime]$_.CreationDate).ToUniversalTime().Ticks}else{0L}
        $ticks=$ticks-($ticks % 10L)
        [pscustomobject]@{Pid=[int]$_.ProcessId;ParentPid=[int]$_.ParentProcessId;StartedUtc=$ticks;
            CpuSeconds=if($null -ne $_.KernelModeTime -and $null -ne $_.UserModeTime){([double]$_.KernelModeTime+[double]$_.UserModeTime)/10000000.0}else{$null};
            WorkingSetBytes=$_.WorkingSetSize;PrivateBytes=$_.PrivatePageCount;ReadBytes=$_.ReadTransferCount;WriteBytes=$_.WriteTransferCount}
    })
}
function _AddEccProfileReading {
    param($Readings,[string]$Name,$Value,[Ecc.ReadingQuality]$Quality,[double]$Seconds)
    $number=$null
    if($Quality -eq [Ecc.ReadingQuality]::Valid -and $null -ne $Value){
        $number=[double]$Value
        if([double]::IsNaN($number) -or [double]::IsInfinity($number) -or $number -lt 0){$number=$null}
    }
    if($Quality -eq [Ecc.ReadingQuality]::Valid -and $null -eq $number){$Quality=[Ecc.ReadingQuality]::Unavailable}
    $Readings.Add([Ecc.MetricReading]::new($Name,$number,$Quality,$Seconds))
}
function ConvertTo-EccProfilePerformanceSamples {
    param([Parameter(Mandatory=$true)][hashtable]$Collector,[Parameter(Mandatory=$true)][hashtable]$Roots,
        [object[]]$Processes=@(),[Parameter(Mandatory=$true)][double]$Seconds,[datetime]$Utc=[datetime]::UtcNow,[switch]$TopologyUnavailable)
    # Keep the operation result and original exception independent of REC.
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='completed'
    try{
        if($Collector.LogicalProcessors -le 0){throw 'Logical processor count must be positive.'}
        $byPid=@{};$duplicate=@{}
        foreach($process in $Processes){
            if($process.Pid -le 0 -or $process.StartedUtc -le 0){continue}
            if($byPid.ContainsKey([int]$process.Pid)){$duplicate[[int]$process.Pid]=$true}
            $byPid[[int]$process.Pid]=$process
        }
        $sets=@{};$qualities=@{};$claims=@{};$signatures=@{}
        foreach($prefix in $Roots.Keys){
            $rootList=$Roots[$prefix]
            $signature=(@($rootList|ForEach-Object {([string]$_.Pid)+':'+$_.StartedUtc+':'+$_.Kind}|Sort-Object) -join '|')
            $signatures[$prefix]=$signature
            $old=$Collector.Profiles[$prefix]
            if(-not $old -or $old.Signature -ne $signature){
                $old=@{Signature=$signature;Generation=[guid]::NewGuid().ToString('N');Owned=@{};Baselines=@{};LastSeen=$Seconds}
                $Collector.Profiles[$prefix]=$old
            }
            $old.LastSeen=$Seconds
            $owned=@{};$quality=[Ecc.ReadingQuality]::Valid;$invalidRoot=$false
            if($rootList.Count -eq 0){$quality=[Ecc.ReadingQuality]::Stopped}
            elseif($TopologyUnavailable){$quality=[Ecc.ReadingQuality]::Unavailable}
            else{
                foreach($root in $rootList){
                    $process=$byPid[[int]$root.Pid]
                    if($root.StartedUtc -le 0){$invalidRoot=$true;continue}
                    if($process -and $process.StartedUtc -eq $root.StartedUtc -and -not $duplicate.ContainsKey([int]$root.Pid)){$owned[[int]$process.Pid]=$process}
                    elseif($process){$invalidRoot=$true}
                }
                # Keep verified descendants after a wrapper exits, but never across a
                # changed root signature or PID creation-identity change.
                foreach($processId in $old.Owned.Keys){
                    $process=$byPid[[int]$processId]
                    if($process -and $process.StartedUtc -eq $old.Owned[$processId] -and -not $duplicate.ContainsKey([int]$processId)){$owned[[int]$processId]=$process}
                }
                $changed=$true
                while($changed){
                    $changed=$false
                    foreach($process in $byPid.Values){
                        if($owned.ContainsKey([int]$process.Pid) -or $duplicate.ContainsKey([int]$process.Pid)){continue}
                        $parent=$owned[[int]$process.ParentPid]
                        if($parent -and $process.StartedUtc -ge $parent.StartedUtc){$owned[[int]$process.Pid]=$process;$changed=$true}
                    }
                }
                if($invalidRoot -or $owned.Count -eq 0){$quality=[Ecc.ReadingQuality]::Unavailable}
            }
            $sets[$prefix]=$owned;$qualities[$prefix]=$quality
            foreach($processId in $owned.Keys){if(-not $claims.ContainsKey($processId)){$claims[$processId]=[Collections.Generic.List[string]]::new()};$claims[$processId].Add([string]$prefix)}
        }
        foreach($claim in $claims.Values){if($claim.Count -gt 1){foreach($prefix in $claim){$qualities[$prefix]=[Ecc.ReadingQuality]::Ambiguous}}}
        $results=@{}
        foreach($prefix in $Roots.Keys){
            $old=$Collector.Profiles[$prefix];$owned=$sets[$prefix];$quality=$qualities[$prefix]
            $cpu=0.0;$working=0.0;$private=0.0;$read=0.0;$write=0.0
            $cpuQuality=$quality;$memoryQuality=$quality;$privateQuality=$quality;$ioReadQuality=$quality;$ioWriteQuality=$quality
            $nextOwned=@{};$nextBaselines=@{}
            if($quality -eq [Ecc.ReadingQuality]::Valid){
                foreach($processId in $owned.Keys){
                    $process=$owned[$processId];$identity=([string]$processId)+':'+$process.StartedUtc
                    $nextOwned[$processId]=$process.StartedUtc
                    $previous=$old.Baselines[$identity];$elapsed=if($previous){$Seconds-$previous.Seconds}else{0}
                    $sanitized=@{}
                    foreach($counter in @('CpuSeconds','WorkingSetBytes','PrivateBytes','ReadBytes','WriteBytes')){
                        $value=$process.$counter
                        if($null -ne $value -and ([double]::IsNaN([double]$value) -or [double]::IsInfinity([double]$value) -or [double]$value -lt 0)){$value=$null}
                        $sanitized[$counter]=$value
                        switch($counter){
                            CpuSeconds {
                                if($null -eq $value){$cpuQuality=[Ecc.ReadingQuality]::Unavailable}
                                elseif(-not $previous -or $null -eq $previous.Cpu -or $elapsed -le 0 -or $value -lt $previous.Cpu){if($cpuQuality -ne [Ecc.ReadingQuality]::Unavailable){$cpuQuality=[Ecc.ReadingQuality]::Baseline}}
                                else{$cpu+=100.0*([double]$value-$previous.Cpu)/$elapsed/$Collector.LogicalProcessors}
                            }
                            WorkingSetBytes {if($null -eq $value){$memoryQuality=[Ecc.ReadingQuality]::Unavailable}else{$working+=[double]$value}}
                            PrivateBytes {if($null -eq $value){$privateQuality=[Ecc.ReadingQuality]::Unavailable}else{$private+=[double]$value}}
                            ReadBytes {
                                if($null -eq $value){$ioReadQuality=[Ecc.ReadingQuality]::Unavailable}
                                elseif(-not $previous -or $null -eq $previous.Read -or $elapsed -le 0 -or $value -lt $previous.Read){if($ioReadQuality -ne [Ecc.ReadingQuality]::Unavailable){$ioReadQuality=[Ecc.ReadingQuality]::Baseline}}
                                else{$read+=([double]$value-$previous.Read)/$elapsed}
                            }
                            WriteBytes {
                                if($null -eq $value){$ioWriteQuality=[Ecc.ReadingQuality]::Unavailable}
                                elseif(-not $previous -or $null -eq $previous.Write -or $elapsed -le 0 -or $value -lt $previous.Write){if($ioWriteQuality -ne [Ecc.ReadingQuality]::Unavailable){$ioWriteQuality=[Ecc.ReadingQuality]::Baseline}}
                                else{$write+=([double]$value-$previous.Write)/$elapsed}
                            }
                        }
                    }
                    $nextBaselines[$identity]=@{Seconds=$Seconds;Cpu=$sanitized.CpuSeconds;Read=$sanitized.ReadBytes;Write=$sanitized.WriteBytes}
                }
                # A disappearing child means its final CPU/I/O delta is unknown. Start a
                # fresh interval rather than presenting a silently partial total as exact.
                foreach($processId in $old.Owned.Keys){if(-not $nextOwned.ContainsKey($processId)){
                    if($cpuQuality -eq [Ecc.ReadingQuality]::Valid){$cpuQuality=[Ecc.ReadingQuality]::Baseline}
                    if($ioReadQuality -eq [Ecc.ReadingQuality]::Valid){$ioReadQuality=[Ecc.ReadingQuality]::Baseline}
                    if($ioWriteQuality -eq [Ecc.ReadingQuality]::Valid){$ioWriteQuality=[Ecc.ReadingQuality]::Baseline}
                }}
            }elseif($TopologyUnavailable -and $rootList.Count -gt 0){
                # Keep only previous numeric identities during a temporary topology failure;
                # clear deltas so recovery cannot bridge an unobserved interval.
                $nextOwned=$old.Owned
            }
            $old.Owned=$nextOwned;$old.Baselines=$nextBaselines
            if($cpu -gt 100.01 -or $Collector.LogicalProcessors -le 0){$cpuQuality=[Ecc.ReadingQuality]::Unavailable}
            $readings=[Collections.Generic.List[Ecc.MetricReading]]::new()
            _AddEccProfileReading $readings 'cpu.percent' $cpu $cpuQuality $Seconds
            _AddEccProfileReading $readings 'ram.working_set.bytes' $working $memoryQuality $Seconds
            _AddEccProfileReading $readings 'ram.private.bytes' $private $privateQuality $Seconds
            _AddEccProfileReading $readings 'io.read.bytes_per_second' $read $ioReadQuality $Seconds
            _AddEccProfileReading $readings 'io.write.bytes_per_second' $write $ioWriteQuality $Seconds
            $diskQuality=if($quality -eq [Ecc.ReadingQuality]::Stopped){$quality}else{[Ecc.ReadingQuality]::Unavailable}
            _AddEccProfileReading $readings 'disk.read.bytes_per_second' $null $diskQuality $Seconds
            _AddEccProfileReading $readings 'disk.write.bytes_per_second' $null $diskQuality $Seconds
            $results[$prefix]=[Ecc.PerformanceSample]::new($Utc,$Seconds,($Collector.Session+':'+$old.Generation),$readings.ToArray())
        }
        foreach($prefix in @($Collector.Profiles.Keys)){if(-not $Roots.ContainsKey($prefix)){$Collector.Profiles.Remove($prefix)}}
        return $results
    }catch{
        $classicOutcome=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{'failed'}
        throw
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('ProfilePerformance.psm1','Convert the process snapshot to per-server performance samples','The collector could not produce a profile sample. Verify a positive processor count and current process identities. Wait for a fresh sample instead of reporting zero.',$classicStart,$classicOutcome)}
        }catch{}
    }
}
function Invoke-EccProfilePerformanceSample {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState,[Parameter(Mandatory=$true)][hashtable]$Collector)
    if($SharedState.StopMetricsWorker){return}
    # This existing MTA metrics-worker call owns one topology snapshot and its
    # numeric baselines. Preparing samples, discarding stale roots and admitting
    # history are separate outcomes; none establishes UI application or paint.
    $observation=@{attemptId=[guid]::NewGuid().ToString('N');startedAtUtc=[datetime]::UtcNow.ToString('o');startedAtTicks=[Diagnostics.Stopwatch]::GetTimestamp();outcome='failed';stage='roots';rootsCaptured=$null;samplesProduced=$null;samplesForPublication=$null;considered=0;accepted=0;refused=0;skippedDeleted=0;skippedChanged=0;historyAttempts=0;historyFailed=0;topologyOutcome='not_needed';diskOutcome='not_requested';legacyIncompleteCondition=$null;rootsMs=$null;topologyMs=$null;priorityMs=$null;conversionMs=$null;diskMs=$null;publicationMs=$null;historyMs=$null}
    $samples=$null
    try{
    $started=[Ecc.PerformanceHistory]::NowSeconds
    $phase=[Diagnostics.Stopwatch]::GetTimestamp()
    try{
        $roots=_GetEccProfileRoots $SharedState;$observation.rootsCaptured=$roots.Count
        if(-not $Collector.Debug){$Collector.Debug=New-EccActivityDebugState $SharedState}
        try{
            $rootSignature=(@(foreach($prefix in @($roots.Keys|Sort-Object)){[string]$prefix+':'+(@($roots[$prefix]|ForEach-Object {([string]$_.Pid)+':'+$_.StartedUtc+':'+$_.Kind}) -join ',')}) -join '|')
            Write-EccActivityDebug $Collector.Debug 'roots' $rootSignature 'profile-metrics-roots-changed' $roots.Count
        }catch{}
        if($roots.Count -gt 64){throw 'Profile telemetry supports at most 64 profiles; collection refused rather than partially attributed.'}
    }finally{$observation.rootsMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    $processes=@();$failed=$false;$failure='';$observation.stage='topology'
    if(@($roots.Values|Where-Object Count -gt 0).Count){
        $phase=[Diagnostics.Stopwatch]::GetTimestamp();$observation.topologyOutcome='failed'
        try{$processes=@(_ReadEccProfileTopology);$observation.topologyOutcome='returned'}catch{$failed=$true;$failure='topology_unavailable'}
        finally{$observation.topologyMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    }
    if($SharedState.StopMetricsWorker){$observation.outcome='cancelled';return}
    $now=[Ecc.PerformanceHistory]::NowSeconds
    # Reuse this cycle's one numeric process snapshot; priority work runs off the UI thread.
    $observation.stage='priority';$phase=[Diagnostics.Stopwatch]::GetTimestamp()
    try{[void](Invoke-EccPriorityDescendantCycle $SharedState $processes -TopologyUnavailable:$failed)}
    finally{$observation.priorityMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    if($SharedState.StopMetricsWorker){$observation.outcome='cancelled';return}
    $observation.stage='conversion';$phase=[Diagnostics.Stopwatch]::GetTimestamp()
    try{$samples=ConvertTo-EccProfilePerformanceSamples $Collector $roots $processes $now -TopologyUnavailable:$failed;$observation.samplesProduced=$samples.Count}
    finally{$observation.conversionMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    try{
        $ownedCount=0
        $ownedSignature=(@(foreach($prefix in @($Collector.Profiles.Keys|Sort-Object)){
            $owned=$Collector.Profiles[$prefix].Owned;$ownedCount+=$owned.Count
            [string]$prefix+':'+(@($owned.Keys|Sort-Object|ForEach-Object {([string]$_)+':'+$owned[$_]}) -join ',')
        }) -join '|')
        Write-EccActivityDebug $Collector.Debug 'owned' $ownedSignature 'profile-metrics-owned-processes-changed' $ownedCount
    }catch{}
    $diskWorker=$SharedState.ProfileDiskWorker
    if($diskWorker -and (-not $Collector.ContainsKey('DiskWorker') -or [object]::ReferenceEquals($diskWorker,$Collector.DiskWorker))){
        $observation.stage='disk';$observation.diskOutcome='failed';$phase=[Diagnostics.Stopwatch]::GetTimestamp()
        try{$samples=Invoke-EccProfileDiskCollection $SharedState $Collector $samples $diskWorker;$observation.diskOutcome='returned'}
        finally{$observation.diskMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        if($SharedState.StopMetricsWorker){$observation.outcome='cancelled';return}
        $now=[Ecc.PerformanceHistory]::NowSeconds
    }
    $observation.samplesForPublication=$samples.Count
    # Recheck captured root signatures before publication; remove/restart can occur
    # while CIM is sampling. The next cycle establishes the new runtime baseline.
    # Preserve these guards exactly: counters observe decisions without retrying
    # stale samples or changing cancellation once publication has begun.
    $observation.stage='publication';$phase=[Diagnostics.Stopwatch]::GetTimestamp()
    try{
        $current=_GetEccProfileRoots $SharedState;$published=0;$refused=0
        foreach($prefix in $samples.Keys){
            $observation.considered++
            if(-not $current.ContainsKey($prefix)){$observation.skippedDeleted++;continue}
            $signature=(@($current[$prefix]|ForEach-Object {([string]$_.Pid)+':'+$_.StartedUtc+':'+$_.Kind}|Sort-Object) -join '|')
            if($signature -ne $Collector.Profiles[$prefix].Signature){$observation.skippedChanged++;continue}
            $observation.historyAttempts++;$appendAt=[Diagnostics.Stopwatch]::GetTimestamp()
            if($null -eq $observation.historyMs){$observation.historyMs=0.0}
            $admission=$null;$appendOutcome='failed'
            try{
                if(Invoke-EccHistoryAppend $SharedState.PerformanceHistory ('profile:'+$prefix) $samples[$prefix] ([ref]$admission)){$published++;$observation.accepted++;$appendOutcome='accepted'}else{$refused++;$observation.refused++;$appendOutcome='refused'}
            }catch{$observation.historyFailed++;throw} # Earlier accepted siblings stay accepted.
            finally{
                $appendEnded=[Diagnostics.Stopwatch]::GetTimestamp();$observation.historyMs+=($appendEnded-$appendAt)*1000.0/[Diagnostics.Stopwatch]::Frequency
                $mergeAt=[Diagnostics.Stopwatch]::GetTimestamp()
                try{$observation.historyAdmissions=_MergeEccProfileHistoryAdmission $observation.historyAdmissions $admission $appendOutcome $appendAt $appendEnded ([Threading.Thread]::CurrentThread.ManagedThreadId)}catch{}
                finally{$observation.historyAggregationMs+=([Diagnostics.Stopwatch]::GetTimestamp()-$mergeAt)*1000.0/[Diagnostics.Stopwatch]::Frequency}
            }
        }
    }finally{$observation.publicationMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phase)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    $observation.stage='status'
    $incomplete=@($samples.Keys|Where-Object {$samples[$_].Find('cpu.percent').Quality -in @([Ecc.ReadingQuality]::Unavailable,[Ecc.ReadingQuality]::Ambiguous) -or $samples[$_].Find('ram.working_set.bytes').Quality -eq [Ecc.ReadingQuality]::Unavailable})
    $diskStatus=if($SharedState['_MetricProfileDiskStatus']){$SharedState['_MetricProfileDiskStatus'].Phase+': '+$SharedState['_MetricProfileDiskStatus'].Detail}else{'Unavailable - disk collector not initialized'}
    # Disk delivery/accounting/merge health is copied separately from worker
    # phase and from this collector's history publication counts. A merged
    # reading does not establish that history accepted it or the UI painted it.
    $SharedState['_MetricProfileCollectorStatus']=[pscustomobject]@{Seconds=$now;StartedSeconds=$started;SamplingSeconds=$now-$started;SampledAt=[datetime]::UtcNow;Published=$published;Refused=$refused;IncompleteProfiles=[string[]]$incomplete;TopologyUnavailable=$failed;DiskProvider=$diskStatus;DiskIntervalHealth=$SharedState['_MetricProfileDiskStatus'].IntervalHealth;Failure=$failure}
    try{Write-EccActivityDebug $Collector.Debug 'quality' (([string]$failed)+'|'+$published+'|'+$refused+'|'+($incomplete -join '|')+'|'+[string]$SharedState['_MetricProfileDiskStatus'].Phase) 'profile-metrics-quality-changed' $incomplete.Count}catch{}
    $problem=[bool]($failed -or $refused -or $incomplete.Count);$observation.legacyIncompleteCondition=$problem
    $wasIncomplete=$Collector.Warnings.Incomplete -eq $true
    if($problem -and (-not $wasIncomplete -or $null -eq $Collector.Warnings.Last -or $now-$Collector.Warnings.Last -ge 30)){
        # Keep the original warning/cause route. Track admission, not delivery:
        # only a warning actually queued can have a matching human recovery.
        try{
            if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[WARN][GUI] Profile performance incomplete: topology unavailable='+$failed+'; refused='+$refused+'; unavailable/ambiguous='+$incomplete.Count);$Collector.Warnings.Reported=$true}
        }catch{}
        $Collector.Warnings.Last=$now
    }
    $Collector.Warnings.Incomplete=$problem
    if(-not $problem -and $wasIncomplete){
        try{
            if($Collector.Warnings.Reported -and $null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[INFO][ProfileMetrics] ECC profile collection no longer meets the previously warned incomplete condition. History accepted='+$published+', refused='+$refused+', skipped deleted='+$observation.skippedDeleted+', skipped changed='+$observation.skippedChanged+'. Baseline, stopped and unavailable disk/private/I/O readings may remain; this does not certify every provider or graph painting.')}
        }catch{} # Optional recovery prose cannot replace a committed sample result.
        $Collector.Warnings.Reported=$false
    }
    $observation.outcome='completed';$observation.stage='returned'
    }finally{
        # Evidence failure must preserve original exceptions, cancellation and
        # accepted siblings. The observer never samples, retries or traces.
        try{_PublishEccProfileHealth $SharedState $Collector $observation $samples}catch{}
    }
}
function _MergeEccProfileHistoryAdmission {
    param($Prior,$Receipt,[string]$Outcome,[long]$Started,[long]$Ended,[int]$Thread)
    # One transactional scalar accumulator belongs to this producer attempt.
    # Never retain samples, per-profile identities or receipt lists. A failed
    # optional merge leaves the previous accumulator intact; the outer owner
    # later accounts for that call as unknown from its own functional counts.
    $next=@{observed=0;known=0;unsupported=0;invalid=0;accepted=0;expired=0;timelineLimit=0;outOfOrder=0;invalidInput=0;unexpectedFailure=0;ownerStatus='none';ownerId=$null;firstAttemptId=$null;lastAttemptId=$null;firstStartedAtTicks=$null;lastEndedAtTicks=$null;firstStartedAtUtc=$null;lastEndedAtUtc=$null;nativeExecutionMs=0.0;storeLockWaitMs=0.0;storeExecutionMs=0.0;knownCallMs=0.0;lockMeasured=0;createdTimelines=0;overwritten=0;expiredSamples=0L;expiredTimelines=0L;referenceChanges=0;clockAdvances=0}
    if($Prior){foreach($key in @($next.Keys)){$next[$key]=$Prior[$key]}}
    $next.observed++
    if($Receipt -and $Receipt['status'] -eq 'unsupported'){$next.unsupported++;return $next}
    if(-not $Receipt -or $Receipt['status'] -ne 'available'){$next.invalid++;return $next}
    $valid=$true
    $id=[guid]::Empty
    foreach($key in @('ownerId','attemptId')){if($Receipt[$key] -isnot [string] -or -not [guid]::TryParseExact($Receipt[$key],'N',[ref]$id)){$valid=$false}}
    foreach($key in @('startedAtTicks','endedAtTicks','callingManagedThreadId')){if(($Receipt[$key] -isnot [int] -and $Receipt[$key] -isnot [long]) -or $Receipt[$key] -lt 0){$valid=$false}}
    if($Receipt['startedAtTicks'] -lt $Started -or $Receipt['endedAtTicks'] -gt $Ended -or $Receipt['startedAtTicks'] -gt $Receipt['endedAtTicks'] -or $Receipt['callingManagedThreadId'] -ne $Thread){$valid=$false}
    foreach($key in @('executionMs','storeLockWaitMs','storeExecutionMs')){
        $value=$Receipt[$key];if($null -eq $value -and $key -ne 'executionMs'){continue}
        if($value -isnot [double] -or [double]::IsNaN($value) -or [double]::IsInfinity($value) -or $value -lt 0){$valid=$false}
    }
    if(($null -eq $Receipt['storeLockWaitMs']) -ne ($null -eq $Receipt['storeExecutionMs'])){$valid=$false}
    if($null -ne $Receipt['storeLockWaitMs'] -and $Receipt['storeLockWaitMs']+$Receipt['storeExecutionMs'] -gt $Receipt['executionMs']+0.000001){$valid=$false}
    foreach($key in @('startedAtUtc','endedAtUtc')){$date=[datetime]::MinValue;if($Receipt[$key] -isnot [string] -or -not [datetime]::TryParseExact($Receipt[$key],'o',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::RoundtripKind,[ref]$date) -or $date.Kind -ne [DateTimeKind]::Utc){$valid=$false}}
    $reason=$Receipt['reason'];$field=switch($reason){accepted {'accepted'};expired {'expired'};timeline_limit {'timelineLimit'};out_of_order {'outOfOrder'};invalid_input {'invalidInput'};unexpected_failure {'unexpectedFailure'};default {$null}}
    if(-not $field){$valid=$false}
    if($reason -in @('accepted','expired','timeline_limit','out_of_order') -and ($Receipt['phase'] -ne 'admission' -or $Receipt['advanceReturned'] -isnot [bool] -or -not $Receipt['advanceReturned'])){$valid=$false}
    if($reason -in @('accepted','expired','timeline_limit') -and $Receipt['errorType'] -ne 'none'){$valid=$false}
    if($reason -in @('out_of_order','invalid_input') -and $Receipt['errorType'] -ne 'argument'){$valid=$false}
    if($reason -eq 'invalid_input' -and $Receipt['phase'] -ne 'validation'){$valid=$false}
    if($Outcome -eq 'accepted'){if($reason -ne 'accepted' -or $Receipt['accepted'] -isnot [bool] -or -not $Receipt['accepted']){$valid=$false}}
    elseif($Outcome -eq 'refused'){if($reason -notin @('expired','timeline_limit') -or $Receipt['accepted'] -isnot [bool] -or $Receipt['accepted']){$valid=$false}}
    elseif($Outcome -eq 'failed'){if($reason -notin @('out_of_order','invalid_input','unexpected_failure') -or $null -ne $Receipt['accepted']){$valid=$false}}else{$valid=$false}
    foreach($key in @('expiredSamples','expiredTimelines')){$value=$Receipt[$key];if($null -ne $value -and (($value -isnot [int] -and $value -isnot [long]) -or $value -lt 0)){$valid=$false}}
    foreach($key in @('createdTimeline','overwritten','retainedReferencesChanged','clockAdvanced')){if($null -ne $Receipt[$key] -and $Receipt[$key] -isnot [bool]){$valid=$false}}
    if(-not $valid){$next.invalid++;return $next}
    $next.known++;$next[$field]++
    if($next.known -eq 1){$next.ownerStatus='single';$next.ownerId=$Receipt['ownerId'];$next.firstAttemptId=$Receipt['attemptId'];$next.firstStartedAtTicks=$Receipt['startedAtTicks'];$next.firstStartedAtUtc=$Receipt['startedAtUtc']}
    elseif($next.ownerStatus -eq 'single' -and $next.ownerId -ne $Receipt['ownerId']){$next.ownerStatus='multiple';$next.ownerId=$null}
    $next.lastAttemptId=$Receipt['attemptId'];$next.lastEndedAtTicks=$Receipt['endedAtTicks'];$next.lastEndedAtUtc=$Receipt['endedAtUtc']
    $next.nativeExecutionMs+=$Receipt['executionMs'];$next.knownCallMs+=($Ended-$Started)*1000.0/[Diagnostics.Stopwatch]::Frequency
    if($null -ne $Receipt['storeLockWaitMs']){$next.lockMeasured++;$next.storeLockWaitMs+=$Receipt['storeLockWaitMs'];$next.storeExecutionMs+=$Receipt['storeExecutionMs']}
    if($Receipt['createdTimeline']){$next.createdTimelines++};if($Receipt['overwritten']){$next.overwritten++};if($Receipt['retainedReferencesChanged']){$next.referenceChanges++};if($Receipt['clockAdvanced']){$next.clockAdvances++}
    if($null -ne $Receipt['expiredSamples']){$next.expiredSamples+=$Receipt['expiredSamples']};if($null -ne $Receipt['expiredTimelines']){$next.expiredTimelines+=$Receipt['expiredTimelines']}
    return $next
}
function _GetEccProfileHistoryReasons {
    param($Observation)
    # Subtract only this attempt's exact functional outcomes, never shared store
    # counters. Missing/failed optional evidence cannot erase admitted siblings.
    $attempts=$Observation.historyAttempts
    $fallback=@{status=$(if($attempts){'unknown'}else{'not_attempted'});attempts=$attempts;known=0;observed=0;unsupported=0;invalid=0;unobserved=$attempts;accepted=0;expired=0;timelineLimit=0;outOfOrder=0;invalidInput=0;unexpectedFailure=0;unknownAccepted=$Observation.accepted;unknownRefused=$Observation.refused;unknownFailed=$Observation.historyFailed;ownerStatus='none';ownerId=$null;firstAttemptId=$null;lastAttemptId=$null;firstStartedAtTicks=$null;lastEndedAtTicks=$null;firstStartedAtUtc=$null;lastEndedAtUtc=$null;nativeExecutionMs=$null;storeLockWaitMs=$null;storeExecutionMs=$null;knownCallMs=$null;wrapperAndOtherMs=$null;lockMeasured=0;createdTimelines=0;overwritten=0;expiredSamples=0L;expiredTimelines=0L;referenceChanges=0;clockAdvances=0;aggregationMs=$(if($attempts){[double]$Observation.historyAggregationMs}else{$null})}
    try{
        $stats=$Observation.historyAdmissions;if(-not $stats){return $fallback};$result=$fallback.Clone()
        foreach($key in @($stats.Keys)){if($result.ContainsKey($key)){$result[$key]=$stats[$key]}}
        $result.unknownAccepted=$Observation.accepted-$stats.accepted;$result.unknownRefused=$Observation.refused-$stats.expired-$stats.timelineLimit;$result.unknownFailed=$Observation.historyFailed-$stats.outOfOrder-$stats.invalidInput-$stats.unexpectedFailure
        $result.unobserved=$attempts-$stats.observed
        if($stats.known -ne $stats.accepted+$stats.expired+$stats.timelineLimit+$stats.outOfOrder+$stats.invalidInput+$stats.unexpectedFailure -or $stats.observed -ne $stats.known+$stats.unsupported+$stats.invalid -or $result.unobserved -lt 0 -or $result.unknownAccepted -lt 0 -or $result.unknownRefused -lt 0 -or $result.unknownFailed -lt 0){return $fallback}
        $result.status=if(-not $attempts){'not_attempted'}elseif($stats.known -eq $attempts){'available'}elseif($stats.known){'partial'}else{'unknown'}
        if($stats.known){$result.wrapperAndOtherMs=[Math]::Max(0.0,[double]($stats.knownCallMs-$stats.nativeExecutionMs))}else{foreach($key in @('nativeExecutionMs','knownCallMs','wrapperAndOtherMs')){$result[$key]=$null}}
        if(-not $stats.lockMeasured){$result.storeLockWaitMs=$null;$result.storeExecutionMs=$null}
        return $result
    }catch{return $fallback}
}
function _PublishEccProfileHealth {
    param($SharedState,$Collector,$Observation,$Samples)
    $ended=[Diagnostics.Stopwatch]::GetTimestamp();$endedUtc=[datetime]::UtcNow.ToString('o')
    $owner=$Collector.ProfileHealthObserver
    if(-not $owner){$owner=@{ownerId=[guid]::NewGuid().ToString('N');sequence=0L;signature='';lastNoticeTicks=0L;lastValid=@{}};$Collector.ProfileHealthObserver=$owner}
    $owner.sequence++
    # Copy only fixed counters/categories, never profile keys, process creation
    # identities, exception strings, disk status detail or prepared samples.
    $facts=@{ownerId=$owner.ownerId;attemptId=$Observation.attemptId;sequence=$owner.sequence;startedAtUtc=$Observation.startedAtUtc;endedAtUtc=$endedUtc;startedAtTicks=$Observation.startedAtTicks;endedAtTicks=$ended;executionMs=($ended-$Observation.startedAtTicks)*1000.0/[Diagnostics.Stopwatch]::Frequency;callingManagedThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId;providerHealthVerified=$false;workerQueueWaitMs=$null;uiApplicationMs=$null;layoutMs=$null;cleanupMs=$null}
    foreach($key in @('outcome','stage','rootsCaptured','samplesProduced','samplesForPublication','considered','accepted','refused','skippedDeleted','skippedChanged','historyAttempts','historyFailed','topologyOutcome','diskOutcome','legacyIncompleteCondition','rootsMs','topologyMs','priorityMs','conversionMs','diskMs','publicationMs','historyMs')){$facts[$key]=$Observation[$key]}
    $facts.unconsidered=if($null -ne $facts.samplesForPublication){$facts.samplesForPublication-$facts.considered}else{$null}
    $facts.undecided=$facts.considered-$facts.skippedDeleted-$facts.skippedChanged-$facts.historyAttempts
    $facts.historyReasons=_GetEccProfileHistoryReasons $Observation
    $known=$null -ne $Samples;$facts.qualitiesKnown=$known
    foreach($key in @('fields','validFields','staleFields','baselineFields','unavailableFields','stoppedFields','ambiguousFields','diskUnavailableFields','nonDiskUnavailableProfiles','ambiguousProfiles','baselineProfiles','stoppedProfiles','staleProfiles')){$facts[$key]=if($known){0}else{$null}}
    if($known){
        foreach($sample in $Samples.Values){
            $missing=$false;$ambiguous=$false;$baseline=$false;$stopped=$false;$stale=$false
            foreach($reading in $sample.Readings){
                $facts.fields++;$facts[$reading.Quality.ToString().ToLowerInvariant()+'Fields']++
                $disk=$reading.Name.StartsWith('disk.')
                switch($reading.Quality.ToString()){
                    Unavailable {if($disk){$facts.diskUnavailableFields++}else{$missing=$true}}
                    Ambiguous {$ambiguous=$true}
                    Baseline {$baseline=$true}
                    Stopped {$stopped=$true}
                    Stale {$stale=$true}
                }
                if($reading.Quality -eq [Ecc.ReadingQuality]::Valid){
                    $category=if($reading.Name -eq 'cpu.percent'){'cpu'}elseif($reading.Name.StartsWith('ram.')){'memory'}elseif($disk){'disk'}else{'io'}
                    if(-not $owner.lastValid.ContainsKey($category) -or $reading.SourceSeconds -gt $owner.lastValid[$category]){$owner.lastValid[$category]=$reading.SourceSeconds}
                }
            }
            if($missing){$facts.nonDiskUnavailableProfiles++};if($ambiguous){$facts.ambiguousProfiles++};if($baseline){$facts.baselineProfiles++};if($stopped){$facts.stoppedProfiles++};if($stale){$facts.staleProfiles++}
        }
    }
    $seconds=[Ecc.PerformanceHistory]::NowSeconds
    foreach($category in @('cpu','memory','io','disk')){
        # Newest matching valid source seen across prepared samples, including
        # skipped/refused samples. Unknown is not zero or all-profile freshness.
        $facts[$category+'LastValidAgeSeconds']=if($owner.lastValid.ContainsKey($category)){[Math]::Max(0.0,[double]($seconds-$owner.lastValid[$category]))}else{$null}
    }
    if($facts.outcome -eq 'completed' -and ($facts.topologyOutcome -eq 'failed' -or $facts.refused -or $facts.skippedDeleted -or $facts.skippedChanged -or $facts.nonDiskUnavailableProfiles -or $facts.ambiguousProfiles -or $facts.staleProfiles)){$facts.outcome='partial'}
    # Healthy baseline/stopped/optional disk absence do not create warnings or
    # per-sample evidence. Fixed outcome/decision changes and pending summaries
    # are bounded; changing ages, numeric values and profile identities are not
    # signatures. Existing raw incomplete-warning policy remains independent.
    $signature=(@('outcome','stage','topologyOutcome','diskOutcome','accepted','refused','skippedDeleted','skippedChanged','historyFailed','nonDiskUnavailableProfiles','ambiguousProfiles','staleProfiles')|ForEach-Object {[string]$facts[$_]}) -join '|'
    $signature+='|'+((@('status','expired','timelineLimit','outOfOrder','invalidInput','unexpectedFailure','unknownAccepted','unknownRefused','unknownFailed','ownerStatus')|ForEach-Object {[string]$facts.historyReasons[$_]}) -join '|')
    $transition=if(-not $owner.signature){'initial'}elseif($signature -ne $owner.signature){'changed'}elseif($facts.outcome -ne 'completed' -and ($ended-$owner.lastNoticeTicks)*1000.0/[Diagnostics.Stopwatch]::Frequency -ge 30000){'summary'}else{$null}
    $owner.signature=$signature;$facts.transition=$transition
    $facts.observationMs=([Diagnostics.Stopwatch]::GetTimestamp()-$ended)*1000.0/[Diagnostics.Stopwatch]::Frequency
    $SharedState['_MetricProfileHealth']=$facts
    if(-not $transition){return};$owner.lastNoticeTicks=$ended
    try{
        $settings=$SharedState.Settings;$debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
        if($debug -and $null -ne $SharedState.LogQueue){
            $reasons=$facts.historyReasons
            $durationText=@{};foreach($key in @('storeLockWaitMs','storeExecutionMs','wrapperAndOtherMs','aggregationMs')){$durationText[$key]=if($null -eq $reasons[$key]){'not measured'}else{('{0:N3}ms' -f $reasons[$key])}}
            $reasonText=' Native history reasons: accepted='+$reasons.accepted+', refused because samples expired at the store clock='+$reasons.expired+', refused because new timeline slots were full='+$reasons.timelineLimit+', rejected ordering='+$reasons.outOfOrder+', rejected input='+$reasons.invalidInput+', unexpected failures='+$reasons.unexpectedFailure+'. Exact native evidence='+$reasons.status+'; unknown accepted/refused/failed='+$reasons.unknownAccepted+'/'+$reasons.unknownRefused+'/'+$reasons.unknownFailed+'. Timings cover known calls only: lock wait='+$durationText.storeLockWaitMs+', in-lock execution='+$durationText.storeExecutionMs+', receipt/wrapper and other remainder='+$durationText.wrapperAndOtherMs+'; scalar aggregation='+$durationText.aggregationMs+'. Skipped and unconsidered siblings made no history call; acceptance does not prove provider recovery or UI application.'
            $SharedState.LogQueue.Enqueue(('[DEBUG][ProfileMetrics] ECC prepared profile measurements on metrics worker thread {0}; attempt ended {1} at {2}. History admission: considered={3}, accepted={4}, refused={5}, failed calls={6}; skipped because profile disappeared={7} or root signature changed={8}, unconsidered={9}. Topology call={10}, disk step={11}; returned calls do not certify provider health or graph painting. Reading totals: valid={12}, unavailable={13}, baseline={14}, stopped={15}; profiles with unavailable non-disk fields={16}. Attempt={17}, sequence={18}, started UTC={19}, ended UTC={20}; roots={21}ms, topology={22}ms, priority={23}ms, conversion={24}ms, disk={25}ms, publication including history={26}ms, nested history calls={27}ms, execution through status/warnings={28:N3}ms; scalar observation={29:N3}ms excludes output. Queue wait, UI application, layout and cleanup are unmeasured.{30}' -f $facts.callingManagedThreadId,$facts.outcome,$facts.stage,$facts.considered,$facts.accepted,$facts.refused,$facts.historyFailed,$facts.skippedDeleted,$facts.skippedChanged,$facts.unconsidered,$facts.topologyOutcome,$facts.diskOutcome,$facts.validFields,$facts.unavailableFields,$facts.baselineFields,$facts.stoppedFields,$facts.nonDiskUnavailableProfiles,$facts.attemptId,$facts.sequence,$facts.startedAtUtc,$facts.endedAtUtc,$facts.rootsMs,$facts.topologyMs,$facts.priorityMs,$facts.conversionMs,$facts.diskMs,$facts.publicationMs,$facts.historyMs,$facts.executionMs,$facts.observationMs,$reasonText))
        }
    }catch{}
    try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::ProfileMetricsHealth($facts)}}catch{}
}
Export-ModuleMember -Function New-EccProfileCollectorState,ConvertTo-EccProfilePerformanceSamples,Invoke-EccProfilePerformanceSample
