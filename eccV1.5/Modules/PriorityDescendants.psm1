# Numeric planning is passive. The separate guarded executor owns/disposes only a transient target handle.
Import-Module (Join-Path $PSScriptRoot ProcessPriority.psm1) -ErrorAction Stop
function New-EccPriorityDescendantTracker {return @{Roots=@{}}}
function Resolve-EccPriorityDescendants {
    param([Parameter(Mandatory=$true)][hashtable]$Tracker,[Parameter(Mandatory=$true)][AllowEmptyCollection()][object[]]$Roots,
        [AllowEmptyCollection()][object[]]$Processes=@(),[switch]$TopologyUnavailable,[hashtable]$VerifiedJobs=@{})
    # Keep the operation result and original exception independent of REC.
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='completed'
    try{
        $candidates=[Collections.Generic.List[object]]::new()
        $issues=[Collections.Generic.List[string]]::new()
        if($TopologyUnavailable){return [pscustomobject]@{Candidates=@();Issues=@('Process topology unavailable; ownership retained without actions.');Unavailable=$true}}
        if($Roots.Count -gt 128 -or $Processes.Count -gt 32768){throw 'Priority ownership input budget exceeded.'}
        $byPid=@{};$duplicates=@{}
        foreach($row in $Processes){
            $id=[int]$row.Pid
            if($id -le 0 -or [long]$row.StartedUtc -le 0){continue}
            if($byPid.ContainsKey($id)){$duplicates[$id]=$true}else{$byPid[$id]=$row}
        }
        $seen=@{};$sets=@{};$claims=@{};$definitions=@{}
        foreach($root in $Roots){
            $key=([string]$root.Prefix).ToUpperInvariant()+':'+[string]$root.Source
            if($seen.ContainsKey($key)){throw 'Duplicate priority launch root.'}
            $seen[$key]=$true
            if([string]::IsNullOrWhiteSpace($root.Prefix) -or $root.Source -notin @('Server','Fika') -or
                [string]::IsNullOrWhiteSpace($root.Generation) -or [int]$root.Pid -le 0 -or [long]$root.StartedUtc -le 0){throw 'Invalid priority launch identity.'}
            if($root.Requested -eq 'Default'){$Tracker.Roots.Remove($key);continue}
            if($root.Requested -notin @('Idle','BelowNormal','Normal','AboveNormal','High','RealTime')){throw 'Invalid latched priority policy.'}
            $signature=([string]$root.Pid)+':'+[long]$root.StartedUtc+':'+$root.Generation+':'+$root.Requested
            $state=$Tracker.Roots[$key]
            if(-not $state -or $state.Signature -ne $signature){$state=@{Signature=$signature;Owned=@{}};$Tracker.Roots[$key]=$state}
            $owned=@{};$nativeRoot=$byPid[[int]$root.Pid]
            $rootConflict=$duplicates.ContainsKey([int]$root.Pid) -or ($nativeRoot -and [long]$nativeRoot.StartedUtc -ne [long]$root.StartedUtc)
            $jobProof=$VerifiedJobs[$key]
            if($jobProof){
                if($jobProof.Generation -cne $root.Generation -or $jobProof.Pid -ne $root.Pid -or $jobProof.StartedUtc -ne $root.StartedUtc){throw 'Verified job launch binding changed.'}
                # Native membership remains authoritative after the original root exits or its PID is reused.
                # Match it to this cycle's fresh numeric identities; never infer additional parent edges.
                foreach($member in $jobProof.Members){
                    $id=[int]$member.Pid;$row=$byPid[$id]
                    if($row -and -not $duplicates.ContainsKey($id) -and [long]$row.StartedUtc -eq [long]$member.StartedUtc){$owned[$id]=$row}
                }
                if($owned.Count -gt 1024){throw 'Priority per-job ownership budget exceeded.'}
            }
            elseif($rootConflict){$issues.Add($key+': root PID identity changed or duplicated; no descendants authorized.')}
            else{
                if($nativeRoot){$owned[[int]$root.Pid]=$nativeRoot}
                foreach($id in @($state.Owned.Keys)){
                    $row=$byPid[[int]$id]
                    if($row -and -not $duplicates.ContainsKey([int]$id) -and [long]$row.StartedUtc -eq [long]$state.Owned[$id]){$owned[[int]$id]=$row}
                }
                do{
                    $added=$false
                    foreach($row in $byPid.Values){
                        $id=[int]$row.Pid
                        if($owned.ContainsKey($id) -or $duplicates.ContainsKey($id)){continue}
                        $parent=$owned[[int]$row.ParentPid]
                        if($parent -and [long]$row.StartedUtc -ge [long]$parent.StartedUtc){
                            if($owned.Count -ge 1024){throw 'Priority per-root ownership budget exceeded.'}
                            $owned[$id]=$row;$added=$true
                        }
                    }
                }while($added)
                if($owned.Count -eq 0){$issues.Add($key+': no observed verified process; wrapper handoff is unconfirmed.')}
            }
            $sets[$key]=$owned;$definitions[$key]=$root
            foreach($id in $owned.Keys){
                $identity=([string]$id)+':'+[long]$owned[$id].StartedUtc
                if(-not $claims.ContainsKey($identity)){$claims[$identity]=[Collections.Generic.List[string]]::new()}
                $claims[$identity].Add($key)
            }
        }
        foreach($key in @($Tracker.Roots.Keys)){if(-not $seen.ContainsKey($key)){$Tracker.Roots.Remove($key)}}
        foreach($key in $sets.Keys){
            $root=$definitions[$key];$next=@{}
            foreach($id in $sets[$key].Keys){
                $row=$sets[$key][$id];$identity=([string]$id)+':'+[long]$row.StartedUtc
                if($claims[$identity].Count -ne 1){$issues.Add($identity+': conflicting priority ownership; no action authorized.');continue}
                $next[$id]=[long]$row.StartedUtc
                if([int]$id -eq [int]$root.Pid -and [long]$row.StartedUtc -eq [long]$root.StartedUtc){continue} # Direct launch already attempted its own class.
                $candidates.Add([pscustomobject]@{OwnerKey=$key;Prefix=[string]$root.Prefix;Source=[string]$root.Source;
                    Generation=[string]$root.Generation;Requested=[string]$root.Requested;Pid=[int]$id;StartedUtc=[long]$row.StartedUtc;
                    ProofJobGeneration=$(if($VerifiedJobs[$key]){[string]$VerifiedJobs[$key].NativeGeneration}else{''})})
            }
            $Tracker.Roots[$key].Owned=$next
        }
        return [pscustomobject]@{Candidates=$candidates.ToArray();Issues=$issues.ToArray();Unavailable=$false}
    }catch{
        $classicOutcome=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{'failed'}
        throw
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('PriorityDescendants.psm1','Check process ownership before proposing priority changes','The ownership scan failed before returning a plan. Check process identities and limits of 128 roots and 32768 processes. Refresh the process list before applying priority.',$classicStart,$classicOutcome)}
        }catch{}
    }
}
function Set-EccVerifiedDescendantPriority {
    param([Parameter(Mandatory=$true)]$Candidate,[Parameter(Mandatory=$true)][hashtable]$SharedState)
    $process=$null
    # Attempted retains its legacy meaning: guarded executor entered. Write facts are separate.
    $outcome=[ordered]@{Attempted=$false;Applied=$false;DeferredReason='';Failure='';DeferredCode='';WriteAttempted=$false;WriteReturned=$false}
    try{
        if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.StopMetricsWorker){$outcome.DeferredCode='stopping';$outcome.DeferredReason='ECC is stopping.';return [pscustomobject]$outcome}
        $process=[Diagnostics.Process]::GetProcessById([int]$Candidate.Pid)
        [void]$process.Handle # Retain this native object before checking creation or changing scheduling.
        $ticks=$process.StartTime.ToUniversalTime().Ticks;$ticks-=$ticks%10L
        if($process.HasExited -or $ticks -ne [long]$Candidate.StartedUtc){$outcome.DeferredCode='candidate_unavailable';$outcome.DeferredReason='Candidate exited or its PID was reused.';return [pscustomobject]$outcome}
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            $root=if($SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots[$Candidate.OwnerKey]}else{$null}
            $profileStopping=$root -and $SharedState.ShutdownFlags -and $SharedState.ShutdownFlags[$root.Prefix]
            if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.StopMetricsWorker -or $profileStopping -or -not $root -or
                $root.LiveManaged -or $root.Generation -cne $Candidate.Generation -or $root.Requested -cne $Candidate.Requested -or
                ([string]$root.Prefix).ToUpperInvariant() -cne ([string]$Candidate.Prefix).ToUpperInvariant() -or
                $root.Source -cne $Candidate.Source -or -not $SharedState.Profiles.ContainsKey($root.Prefix)){
                $outcome.DeferredCode='owner_changed';$outcome.DeferredReason='Launch ownership changed or profile was removed.';return [pscustomobject]$outcome
            }
            $profile=@{Prefix=$root.Prefix;GameName=$SharedState.Profiles[$root.Prefix].GameName;ProcessPriority=$root.Requested}
            if($Candidate.ProofJobGeneration){
                $binding=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$Candidate.OwnerKey]}else{$null}
                if(-not $binding -or $binding.Generation -cne $root.Generation -or
                    $binding.Pid -ne $root.Pid -or $binding.StartedUtc -ne $root.StartedUtc -or
                    $binding.Owner.GetType().FullName -cne 'Ecc.PriorityLaunchJob' -or
                    $binding.Owner.Generation -cne $Candidate.ProofJobGeneration -or
                    -not $binding.Owner.VerifyMember([int]$Candidate.Pid,[long]$Candidate.StartedUtc)){
                    $outcome.DeferredCode='job_changed';$outcome.DeferredReason='Native job ownership changed.';return [pscustomobject]$outcome
                }
                if($root.Source -eq 'Server' -and ($SharedState.DesktopTrackLaunch -or $binding.RuntimeEntry)){
                    $games=@(Get-EccPriorityServerMembers $SharedState $root.Prefix $binding @($binding.Owner.Snapshot()))
                    if($games.Count -ne 1 -or $games[0].Pid -ne $Candidate.Pid -or $games[0].StartedUtc -ne $Candidate.StartedUtc){
                        $outcome.DeferredCode='owner_changed';$outcome.DeferredReason='No unique verified game matches the reviewed child.';return [pscustomobject]$outcome
                    }
                }
            }elseif($SharedState.DesktopTrackLaunch -or ($SharedState.PriorityLaunchJobs -and $SharedState.PriorityLaunchJobs[$Candidate.OwnerKey])){
                $outcome.DeferredCode='job_changed';$outcome.DeferredReason='Expected native job proof is missing.';return [pscustomobject]$outcome
            }
            $outcome.Attempted=$true
            # A call that throws before returning its receipt leaves write effects unknown.
            $outcome.WriteAttempted=$null;$outcome.WriteReturned=$null
            $result=Set-EccLaunchedProcessPriority -Process $process -Profile $profile -SharedState $SharedState -Source ($root.Source+'Children')
            $outcome.WriteAttempted=$result.WriteAttempted;$outcome.WriteReturned=$result.WriteReturned
            $outcome.Applied=$result.Applied;$outcome.Failure=$result.Failure
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    }catch{$outcome.Failure=$_.Exception.Message}
    finally{if($process){$process.Dispose()}}
    return [pscustomobject]$outcome
}
function Invoke-EccPriorityDescendantCycle {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState,[AllowEmptyCollection()][object[]]$Processes=@(),[switch]$TopologyUnavailable,[switch]$NativeJobsOnly)
    if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.StopMetricsWorker){return}
    $cycleClock=[Diagnostics.Stopwatch]::StartNew()
    $roots=@();$tracker=$null;$failure='';$attempted=0;$applied=0;$skipped=0
    $considered=0;$entered=0;$returned=0;$deferred=0;$failed=0;$unknown=0
    $deferredReasons=@{stopping=0;candidate_unavailable=0;owner_changed=0;job_changed=0;unknown=0}
    try{
        $profiles=@()
        if($SharedState.Profiles){[Threading.Monitor]::Enter($SharedState.Profiles.SyncRoot);try{$profiles=@($SharedState.Profiles.Keys)}finally{[Threading.Monitor]::Exit($SharedState.Profiles.SyncRoot)}}
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if(-not $SharedState.PriorityDescendantTracker){
                $SharedState.PriorityDescendantTracker=New-EccPriorityDescendantTracker
                $SharedState.PriorityDescendantTracker.Attempts=@{}
                $SharedState.PriorityDescendantTracker.Warning=''
            }
            $tracker=$SharedState.PriorityDescendantTracker
            if($SharedState.PriorityLaunchRoots){
                foreach($key in @($SharedState.PriorityLaunchRoots.Keys)){
                    $root=$SharedState.PriorityLaunchRoots[$key]
                    $entries=if($root.Source -eq 'Fika'){$SharedState.FikaHeadlessManagers}else{$SharedState.RunningServers}
                    $profileStopping=$SharedState.ShutdownFlags -and $SharedState.ShutdownFlags[$root.Prefix]
                    if($root.Prefix -notin $profiles -or $profileStopping -or -not $entries -or -not $entries.ContainsKey($root.Prefix)){
                        $SharedState.PriorityLaunchRoots.Remove($key)
                        if($SharedState.ProcessPriorityStatus){$SharedState.ProcessPriorityStatus.Remove($key);$SharedState.ProcessPriorityStatus.Remove($key+'Children')}
                    }else{
                        # Ownership-only jobs need no priority snapshot or writes.
                        if($root.LiveManaged -or $root.Requested -eq 'Default'){continue}
                        if($NativeJobsOnly -and !$SharedState.PriorityLaunchJobs[$key]){continue}
                        $roots+= [pscustomobject]@{Prefix=$root.Prefix;Source=$root.Source;Pid=$root.Pid;StartedUtc=$root.StartedUtc;Generation=$root.Generation;Requested=$root.Requested}
                    }
                }
            }
            if($SharedState.ProcessPriorityStatus){foreach($key in @($SharedState.ProcessPriorityStatus.Keys)){if(($key -split ':')[0] -notin $profiles){$SharedState.ProcessPriorityStatus.Remove($key)}}}
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        # Prune absent launch generations even when topology failed; retain live identity proof on failures.
        $liveOwners=@{};foreach($root in $roots){$liveOwners[$root.Prefix+':'+$root.Source]=$root.Generation}
        foreach($key in @($tracker.Roots.Keys)){if(-not $liveOwners.ContainsKey($key)){$tracker.Roots.Remove($key)}}
        foreach($key in @($tracker.Attempts.Keys)){
            $record=$tracker.Attempts[$key]
            if(-not $liveOwners.ContainsKey($record.OwnerKey) -or $liveOwners[$record.OwnerKey] -cne $record.Generation){$tracker.Attempts.Remove($key)}
        }
        if($roots.Count -eq 0){
            $tracker.Roots.Clear();$tracker.Attempts.Clear()
            $plan=[pscustomobject]@{Candidates=@();Issues=@();Unavailable=$false}
        }else{
            $verifiedJobs=@{}
            if(-not $TopologyUnavailable){
                foreach($root in $roots){
                    $key=$root.Prefix+':'+$root.Source
                    $binding=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key]}else{$null}
                    if($binding){
                        if($binding.Generation -cne $root.Generation -or $binding.Pid -ne $root.Pid -or $binding.StartedUtc -ne $root.StartedUtc -or
                            $binding.Owner.GetType().FullName -cne 'Ecc.PriorityLaunchJob') {throw 'Native job ownership binding is invalid.'}
                        $members=@($binding.Owner.Snapshot())
                        if($root.Source -eq 'Server' -and ($SharedState.DesktopTrackLaunch -or $binding.RuntimeEntry)){
                            $members=@(Get-EccPriorityServerMembers $SharedState $root.Prefix $binding $members)
                        }
                        $verifiedJobs[$key]=@{Generation=$root.Generation;Pid=$root.Pid;StartedUtc=$root.StartedUtc;NativeGeneration=$binding.Owner.Generation;Members=$members}
                    }
                }
            }
            if($NativeJobsOnly){
                # Desktop has no shared machine topology. Use only generation-verified job membership.
                if($verifiedJobs.Count -ne $roots.Count){throw 'Native job ownership changed during priority check.'}
                $Processes=@(foreach($job in $verifiedJobs.Values){$job.Members})
            }
            $plan=Resolve-EccPriorityDescendants $tracker $roots $Processes -TopologyUnavailable:$TopologyUnavailable -VerifiedJobs $verifiedJobs
        }
        if($plan.Unavailable){$failure=$plan.Issues -join '; '}
        elseif($roots.Count -gt 0){
            $observed=@{}
            foreach($row in $Processes){$observed[([string]$row.Pid)+':'+[long]$row.StartedUtc]=$true}
            foreach($key in @($tracker.Attempts.Keys)){
                $record=$tracker.Attempts[$key]
                if(-not $observed.ContainsKey(([string]$record.Pid)+':'+[long]$record.StartedUtc)){$tracker.Attempts.Remove($key)}
            }
            foreach($candidate in $plan.Candidates){
                if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.StopMetricsWorker){break}
                $key=$candidate.OwnerKey+':'+$candidate.Generation+':'+$candidate.Pid+':'+$candidate.StartedUtc
                if($tracker.Attempts.ContainsKey($key)){$skipped++;continue}
                if($tracker.Attempts.Count -ge 8192){throw 'Priority attempt bookkeeping budget exceeded.'}
                $considered++
                $outcome=Set-EccVerifiedDescendantPriority $candidate $SharedState
                # One attempt per process/generation, including refusal/failure, avoids log floods and continuous retuning.
                $tracker.Attempts[$key]=[pscustomobject]@{OwnerKey=$candidate.OwnerKey;Generation=$candidate.Generation;Pid=$candidate.Pid;StartedUtc=$candidate.StartedUtc}
                if($outcome.Attempted){$entered++}
                if($outcome.WriteAttempted -is [bool]){if($outcome.WriteAttempted){$attempted++}}else{$unknown++}
                if($outcome.WriteReturned -eq $true){$returned++}
                if($outcome.Applied){$applied++}
                if($outcome.DeferredReason){$deferred++;$reason=[string]$outcome.DeferredCode;if(-not $deferredReasons.ContainsKey($reason)){$reason='unknown'};$deferredReasons[$reason]++}
                if($outcome.Failure){$failed++;$failure=$outcome.Failure}
            }
            if($plan.Issues.Count){$failure=($plan.Issues -join '; ')+$(if($failure){'; '+$failure}else{''})}
        }
    }catch{$failure=$_.Exception.Message}
    $cycleClock.Stop()
    # Per-cycle scalar accounting, not a new retry log or retained per-process registry.
    # Attempted now counts known write attempts; Considered records the old cycle count explicitly.
    $SharedState.PriorityDescendantStatus=[pscustomobject]@{AtUtc=[datetime]::UtcNow.ToString('o');ElapsedMs=$cycleClock.Elapsed.TotalMilliseconds;Considered=$considered;ExecutorEntered=$entered;Attempted=$attempted;WriteAttempted=$attempted;WriteReturned=$returned;WriteUnknown=$unknown;Applied=$applied;Deferred=$deferred;DeferredReasons=$deferredReasons;Failed=$failed;AlreadyAttempted=$skipped;Failure=$failure;TopologyUnavailable=[bool]$TopologyUnavailable}
    if($tracker -and $tracker.Warning -cne $failure){
        if($failure -and $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[WARN] Profile child-process priority: '+$failure)}
        $tracker.Warning=$failure
    }
}
Export-ModuleMember -Function New-EccPriorityDescendantTracker,Resolve-EccPriorityDescendants,Set-EccVerifiedDescendantPriority,Invoke-EccPriorityDescendantCycle
