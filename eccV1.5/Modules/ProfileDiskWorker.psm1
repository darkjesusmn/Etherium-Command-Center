Import-Module (Join-Path $PSScriptRoot DiskTraceSession.psm1) -ErrorAction Stop
if(-not ('Ecc.ProfileDiskCapture' -as [type])){throw 'Disk capture types are from an older build; fully restart ECC.'}
if(-not [Ecc.DecodedDiskTraceEvent].GetField('ParentProcessId') -or -not [Ecc.DiskCorrelationBatch].GetProperty('ProcessStarts')){
    throw 'Disk lifecycle types are from an older build; fully restart ECC.'
}

function New-EccProfileDiskWorker {
    @{Phase='Idle';Reconnecting=$false;TransientFailures=0;Continuous=[bool]('Ecc.ContinuousProfileDiskCapture' -as [type]);Resources=$null;Ownership=@();Signature='';Verified=@{};Started=0.0;Deadline=0.0;
      NextStart=0.0;Measurement=$null;FreshResult=$null;PendingResult=$null;Detail='Waiting for a running profile.';Warning='';WarningAt=-100.0;
      LastStepAt=$null;StepGapMs=$null;LastIntervalAt=$null;FailureContext=$null;FailureDetail='';Verification=$null;VerificationWasUnavailable=$false;
      DiskHealth=$null;LastIntervalHealth=$null;FailureSequence=0L;LossOwnerId=[guid]::NewGuid().ToString('N');LossPublishedSequence=-1L;LossBundleRetained=$false;CleanupLossSources=@();CleanupCapacitySources=@();CapacityObservationMs=$null}
}
function _GetEccDiskWorkerClock {[double][Diagnostics.Stopwatch]::GetTimestamp()/[Diagnostics.Stopwatch]::Frequency}
function _GetEccDiskLossSources {
    param($Resources)
    # Poll only the known passive owner API. Older loaded types and missing
    # owners remain unknown; never issue a new native query during cleanup.
    foreach($name in @('Owner','Consumer','Sink')){
        $owner=$Resources.$name
        if($null -eq $owner -or $owner.GetType().FullName -notin @('Ecc.DiskTraceSession','Ecc.DiskTraceConsumer','Ecc.DiskTraceCorrelation')){continue}
        try{if($owner.PSObject.Methods['GetLossSnapshot']){foreach($snapshot in $owner.GetLossSnapshot()){if($snapshot.GetType().FullName -eq 'Ecc.DiskTraceLossSnapshot'){$snapshot.ToMetadata()}}}}catch{}
    }
}
function _GetEccDiskCapacitySources {
    param($Resources,$Measurement)
    # Read only known passive APIs at failure/cleanup boundaries. A missing or
    # older owner is unknown; a supported API returning null means no receipt.
    # Never query Windows, hold native event payloads, or sample healthy polls.
    foreach($source in @('correlation','ledger')){
        $owner=if($source -eq 'correlation'){$Resources.Sink}else{$Measurement}
        $entry=@{source=$source;status='unknown';snapshot=$null}
        if($null -ne $owner -and $owner.GetType().FullName -in @('Ecc.DiskTraceCorrelation','Ecc.ProfileDiskCapture','Ecc.ContinuousProfileDiskCapture','Ecc.RollingProfileDiskAccounting')){
            try{if($owner.PSObject.Methods['GetCapacitySnapshot']){
                $snapshot=$owner.GetCapacitySnapshot();$entry.status='no_failure'
                if($snapshot -and $snapshot.GetType().FullName -eq 'Ecc.DiskCapacitySnapshot'){$entry.snapshot=$snapshot.ToMetadata();$entry.status='observed'}
            }}catch{} # Evidence cannot mask the original capture/cleanup error.
        }
        $entry
    }
}
function _PublishEccDiskLoss {
    param($SharedState,$Worker)
    if(-not $Worker.FailureContext -or $Worker.FailureSequence -lt 1){return}
    $retained=$null -ne $Worker.Resources
    $transition=if($Worker.LossPublishedSequence -ne $Worker.FailureSequence){'failure'}elseif($Worker.LossBundleRetained -and -not $retained){'cleanup_returned'}else{$null}
    if(-not $transition){return}
    # Advance before independent sinks. A failed queue cannot replay failure,
    # cleanup or the consumed disk measurement. The pre-cleanup context stays
    # attached to the original failure even after cleanup counters change.
    $Worker.LossPublishedSequence=$Worker.FailureSequence;$Worker.LossBundleRetained=$retained
    if(-not $Worker.LossOwnerId){$Worker.LossOwnerId=[guid]::NewGuid().ToString('N')}
    $record=@{OwnerId=$Worker.LossOwnerId;ParentId=if($Worker.Verification){$Worker.Verification.AttemptId}else{$null};Transition=$transition;
        Phase=$Worker.FailureContext.Phase;FailureSequence=$Worker.FailureSequence;BundleRetained=[bool]$retained;
        BeforeSources=@($Worker.FailureContext.LossSources);CleanupSources=@($Worker.CleanupLossSources);BeforeCapacity=@($Worker.FailureContext.CapacitySources);CleanupCapacity=@($Worker.CleanupCapacitySources);CapacityObservationMs=$Worker.FailureContext.CapacityObservationMs}
    try{[Ecc.Diagnostics]::ProfileDiskTraceLoss($record)}catch{}
    try{
        $settings=$SharedState.Settings;$debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
        if(-not $debug -or $null -eq $SharedState.LogQueue){return}
        $parts=@(foreach($set in @('BeforeSources','CleanupSources')){foreach($source in $record[$set]){if($source.latest){$source.source+' '+$set+' executionMs='+$source.latest.executionMs}}})
        $text=if($transition -eq 'cleanup_returned'){'ECC trace cleanup calls returned on the metrics worker and its retained bundle was cleared; the original failure and loss observations remain. This does not certify any disk interval.'}else{'ECC retained source-specific trace loss observations before metrics-worker cleanup. Missing counters stay unknown; session and header counts are not added or treated as delivery proof.'}
        $pressure=@(foreach($entry in $record.BeforeCapacity){if($entry.status -eq 'observed'){
            $p=$entry.snapshot;$entry.source+' '+$p.category+' occupancy='+$p.occupancy+'/'+$p.capacity
        }else{$entry.source+' capacity evidence='+$entry.status}})
        $text+=' ECC copied pre-clear occupancy before releasing failed state; current empty collections do not mean earlier pressure was zero. '+($pressure -join '; ')+'; capacityObservationMs='+$record.CapacityObservationMs+'.'
        $SharedState.LogQueue.Enqueue('['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+'][DEBUG][GUI] '+$text+' phase='+$record.Phase+'; bundleRetained='+$retained+'; '+$(if($parts.Count){$parts -join '; '}else{'API phase timings=unknown'})+'.')
    }catch{}
}
function _ObserveEccDiskIntervalHealth {
    param($SharedState,$Worker,[hashtable]$Facts)
    if(-not $Worker.DiskHealth){$Worker.DiskHealth=@{OwnerId=[guid]::NewGuid().ToString('N');EpisodeId=$null;Active=$false;StartedAtUtc=$null;Started=0.0;LastNotice=-100.0;LastReason='none';MergedIntervals=0L;LimitedIntervals=0L;Recoveries=0L;ChangedReasons=0L;FailureSequence=-1L}}
    $h=$Worker.DiskHealth;$now=_GetEccDiskWorkerClock
    if($Facts.Scope -eq 'interval'){$h.MergedIntervals++;if($Facts.State -eq 'limited'){$h.LimitedIntervals++}}
    if($h.Active -and $h.LastReason -ne $Facts.Reason){$h.ChangedReasons++}
    $transition=$null
    if($Facts.State -eq 'limited'){
        if(-not $h.Active){$h.Active=$true;$h.EpisodeId=[guid]::NewGuid().ToString('N');$h.Started=$now;$h.StartedAtUtc=[datetime]::UtcNow.ToString('o');$transition='limited'}
        elseif($now-$h.LastNotice -ge 30){$transition='summary'}
    }elseif($Facts.State -eq 'healthy' -and $h.Active){$h.Recoveries++;$transition='recovered';$h.Active=$false}
    elseif($Facts.Scope -eq 'worker_stop' -and $h.Active){$transition='ended';$h.Active=$false}
    $h.LastReason=$Facts.Reason
    $Facts.OwnerId=$h.OwnerId;$Facts.EpisodeId=$h.EpisodeId;$Facts.ParentId=if($Worker.Verification){$Worker.Verification.AttemptId}else{$null}
    $Facts.MergedIntervals=$h.MergedIntervals;$Facts.LimitedIntervals=$h.LimitedIntervals;$Facts.Recoveries=$h.Recoveries;$Facts.ChangedReasons=$h.ChangedReasons
    $Facts.EpisodeStartedAtUtc=$h.StartedAtUtc;$Facts.EpisodeElapsedMs=if($h.EpisodeId){[Math]::Max(0.0,($now-$h.Started)*1000.0)}else{$null}
    if(-not $h.Active -and -not $transition){$Facts.EpisodeId=$null;$Facts.EpisodeStartedAtUtc=$null;$Facts.EpisodeElapsedMs=$null}
    $Facts.CallingManagedThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId
    $Facts.PreviousObserverExecutionMs=$h.LastObserverExecutionMs
    # Detached safe scalar snapshot; no sample/profile/error objects survive.
    $Worker.LastIntervalHealth=[pscustomobject]$Facts.Clone()
    # Phase failure and stop publish their own complete status. A late merge
    # may still record its episode, but must never decorate a successor's status.
    if($SharedState -and $Facts.Scope -eq 'interval'){
        $status=$SharedState._MetricProfileDiskStatus
        if($status -and (-not $SharedState.ContainsKey('ProfileDiskWorker') -or [object]::ReferenceEquals($SharedState.ProfileDiskWorker,$Worker))){
            $status|Add-Member NoteProperty IntervalHealth $Worker.LastIntervalHealth -Force
        }
    }
    if(-not $transition){return} # Frequent healthy/pending intervals stay quiet.
    # Publish independently, after advancing the episode. A failed/missing human
    # queue cannot replay a consumed interval or hide its REC transition.
    $h.LastNotice=$now;$Facts.Transition=$transition
    try{[Ecc.Diagnostics]::ProfileDiskIntervalHealth($Facts)}catch{}
    try{
        if($null -eq $SharedState -or $null -eq $SharedState.LogQueue){return}
        $why=switch($Facts.Reason){
            'attribution_gap'{'owned or unknown completions prevented complete attribution'}
            'frame_missing'{'a current profile had no matching interval frame'}
            'generation_changed'{'a profile generation changed before the frame could be merged'}
            'root_quality_blocked'{'current process measurements blocked profile attribution'}
            'profile_baseline'{'a profile still requires its own baseline'}
            'accounting_unknown'{'the loaded capture API supplied no separate accounting evidence'}
            'transport_unavailable'{'the trace worker failed; current delivery and accounting are unavailable'}
            default{'profile interval readings were unavailable or ambiguous'}
        }
        if($transition -eq 'recovered'){$level='INFO';$text='Profile disk interval attribution recovered on the metrics worker; this fresh interval was delivered, accounted and merged into valid profile readings. Earlier gaps remain unmeasured.'}
        elseif($transition -eq 'ended' -or $Facts.Scope -eq 'phase_failure'){$level=$null;$text=''} # Existing trace failure warning owns its normal notice.
        else{$level='WARN';$text='Profile disk interval attribution is limited on the metrics worker: '+$why+'. Unavailable readings remain unknown; they are not valid zero rates.'}
        $prefix='['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+']'
        if($level){$SharedState.LogQueue.Enqueue($prefix+'['+$level+'][GUI] '+$text)}
        $settings=$SharedState.Settings;$debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
        if($debug){
            $measurements=@(foreach($key in @('AccountingComplete','CorrelationExecutionMs','AccountingExecutionMs','MergeExecutionMs','PreviousObserverExecutionMs','EpisodeElapsedMs','StartSeconds','EndSeconds')){
                $value=$Facts[$key];$key+'='+$(if($null -eq $value){'unknown'}else{[Convert]::ToString($value,[Globalization.CultureInfo]::InvariantCulture)})
            })
            $explanation=if($transition -eq 'recovered'){'fresh delivered accounting and profile readings are usable again'}elseif($transition -eq 'ended'){'the worker stopped with this episode unresolved; recovery was not verified'}else{$why}
            $SharedState.LogQueue.Enqueue($prefix+'[DEBUG][GUI] ECC observed a disk interval '+$transition+' boundary on the metrics worker: '+$explanation+'. Transport, accounting and merged profile readings are separate. transport='+$Facts.Transport+'; '+($measurements -join '; ')+'.')
        }
    }catch{} # Optional publication cannot replace a trace/merge/cleanup error.
}
function _ObserveEccDiskIntervalPhase {
    param($SharedState,$Worker,[string]$Scope='phase_failure')
    $at=[datetime]::UtcNow.ToString('o')
    $facts=@{Scope=$Scope;State=if($Scope -eq 'worker_stop'){'unknown'}else{'limited'};Reason=if($Scope -eq 'worker_stop'){'worker_stopped'}else{'transport_unavailable'};
        Transport=if($Scope -eq 'worker_stop'){'unknown'}else{'unavailable'};AccountingComplete=$null;IntervalConsumed=$null;UnknownCompletions=$null;OwnedUnresolvedCompletions=$null;ExcludedUnrelatedCompletions=$null;
        Valid=$null;Unavailable=$null;Ambiguous=$null;Baseline=$null;Stopped=$null;MissingFrames=$null;GenerationMismatches=$null;RootQualityOverrides=$null;
        StartSeconds=$null;EndSeconds=$null;CorrelationExecutionMs=$null;AccountingExecutionMs=$null;MergeExecutionMs=$null;StartedAtUtc=$at;EndedAtUtc=$at}
    $observerAt=[Diagnostics.Stopwatch]::GetTimestamp()
    try{_ObserveEccDiskIntervalHealth $SharedState $Worker $facts}catch{}finally{if($Worker.DiskHealth){$Worker.DiskHealth.LastObserverExecutionMs=([Diagnostics.Stopwatch]::GetTimestamp()-$observerAt)*1000.0/[Diagnostics.Stopwatch]::Frequency}}
}
function _StartEccDiskVerification {
    param($Worker,[double]$Now)
    # This attempt belongs to the metrics worker, not the UI thread. Scalars
    # survive resource cleanup; no process/profile identity is copied to logs.
    # Sample this phase boundary afresh after trace setup. The caller's step
    # clock still owns its original deadline, but includes earlier native setup.
    $parent=$null;try{$parent=[Ecc.Diagnostics]::CurrentId}catch{}
    $Worker.Verification=@{AttemptId=[guid]::NewGuid().ToString('N');ParentId=$parent;Outcome='started';Published='';
        StartedAtUtc=[datetime]::UtcNow.ToString('o');EndedAtUtc=$null;Started=(_GetEccDiskWorkerClock);ElapsedMs=0.0;ExecutionMs=0.0;
        Attempts=0L;Refused=0L;Expected=0;Verified=0;LastRefusal='none';LastNativeError=$null;CallingManagedThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId}
}
function _GetEccDiskVerificationSnapshot {
    param($Worker)
    if(-not $Worker.Verification){return $null}
    $copy=@{};foreach($key in @('AttemptId','ParentId','Outcome','StartedAtUtc','EndedAtUtc','ElapsedMs','ExecutionMs','Attempts','Refused','Expected','Verified','LastRefusal','LastNativeError','CallingManagedThreadId')){$copy[$key]=$Worker.Verification[$key]}
    [pscustomobject]$copy
}
function _FinishEccDiskVerification {
    param($Worker,[string]$Outcome,[double]$Now)
    $v=$Worker.Verification
    if(-not $v -or $v.Outcome -ne 'started'){return}
    $v.Outcome=$Outcome;$v.EndedAtUtc=[datetime]::UtcNow.ToString('o')
    # Total warmup includes cooperative waits between worker steps. Probe work
    # is timed separately; neither field measures queue wait, UI apply or drain.
    $ended=_GetEccDiskWorkerClock
    $v.ElapsedMs=[Math]::Round([Math]::Max(0.0,($ended-$v.Started)*1000.0),3)
}
function _GetEccDiskVerificationReason {
    param([string]$Reason)
    switch($Reason){
        'probe_unavailable'{'the live process identity was unavailable'}
        'probe_no_result'{'the process probe returned no identity'}
        'probe_exception'{'the process identity probe raised an exception'}
        'creation_mismatch'{'process creation did not match profile ownership'}
        'trace_lifetime_missing'{'the trace had no usable process lifetime'}
        'trace_lifetime_changed'{'the trace process lifetime changed during the check'}
        'stale_or_conflicting'{'the identity observation was stale or conflicting'}
        'legacy_refusal'{'the older identity API refused verification without structured evidence'}
        default{'no refused identity check was observed'}
    }
}
function _PublishEccDiskVerification {
    param($SharedState,$Worker)
    $v=$Worker.Verification
    if(-not $v -or $v.Published -eq $v.Outcome){return}
    # Advance before best-effort sinks. A missing queue/recorder must never
    # replay a native probe, change publication authority or delay cleanup.
    $transitions=if(-not $v.Published -and $v.Outcome -ne 'started'){@('started',$v.Outcome)}else{@($v.Outcome)}
    $v.Published=$v.Outcome
    foreach($transition in $transitions){
        $facts=_GetEccDiskVerificationSnapshot $Worker
        if($transition -eq 'started'){
            $facts.Outcome='started';$facts.EndedAtUtc=$null;$facts.Attempts=0L;$facts.Refused=0L;$facts.Verified=0;$facts.Expected=0
            $facts.ElapsedMs=0.0;$facts.ExecutionMs=0.0;$facts.LastRefusal='none';$facts.LastNativeError=$null
        }
        try{$record=@{};foreach($property in $facts.PSObject.Properties){$record[$property.Name]=$property.Value};[Ecc.Diagnostics]::ProfileDiskVerification($record)}catch{} # Optional older recorder cannot block the worker.
        try{
            $settings=$SharedState.Settings
            $debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
            if($debug -and $null -ne $SharedState.LogQueue){
                $text=if($transition -eq 'started'){'ECC is checking profile process creation and trace lifetimes on the metrics worker before admitting a disk window.'}
                    elseif($transition -eq 'verified'){'ECC verified the profile process identities on the metrics worker; the disk window can start, but transport delivery and rates still require certification.'}
                    elseif($transition -eq 'discarded'){'ECC discarded disk identity verification because profile ownership changed; the old attempt cannot admit a window.'}
                    elseif($transition -eq 'cancelled'){'ECC cancelled disk identity verification while stopping the metrics worker; no disk window was admitted.'}
                    else{'ECC could not verify profile disk identities on the metrics worker; '+(_GetEccDiskVerificationReason $facts.LastRefusal)+'. No disk rates were published; retained trace cleanup and retry backoff belong to the worker.'}
                $SharedState.LogQueue.Enqueue('['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+'][DEBUG][GUI] '+$text+' attempt='+$facts.AttemptId+'; verificationElapsedMs='+$facts.ElapsedMs+'; identityCheckExecutionMs='+$facts.ExecutionMs+'; checked='+$facts.Attempts+'; refused='+$facts.Refused+'; verified='+$facts.Verified+'/'+$facts.Expected+'.')
            }
        }catch{}
    }
    if($v.Outcome -eq 'failed'){$Worker.VerificationWasUnavailable=$true}
    elseif($v.Outcome -eq 'verified' -and $Worker.VerificationWasUnavailable){
        $Worker.VerificationWasUnavailable=$false
        try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+'][INFO][GUI] Profile disk identity verification recovered; the new window may start. Disk delivery and attribution still require certification.')}}catch{}
    }
}
function _NewEccDiskWorkerResources {
    $ErrorActionPreference='Stop'
    $owner=[Ecc.DiskTraceSession]::new();$sink=[Ecc.DiskTraceCorrelation]::new()
    @{Owner=$owner;Sink=$sink;Consumer=[Ecc.DiskTraceConsumer]::new($owner.Name,$sink);Probe=[Ecc.WindowsDiskProcessProbe]::new()}
}
function _NewEccDiskWorkerMeasurement {
    param($Resources,[Ecc.DiskProfileOwnership[]]$Ownership)
    [Ecc.ProfileDiskCapture]::new($Resources.Owner,$Resources.Sink,$Ownership,[Diagnostics.Stopwatch]::GetTimestamp())
}
function _GetEccDiskWorkerSnapshot {
    param($Collector,$Samples)
    $result=@{}
    foreach($prefix in $Samples.Keys){
        $sample=$Samples[$prefix];$quality=$sample.Find('ram.working_set.bytes').Quality
        if($quality -ne [Ecc.ReadingQuality]::Valid){continue}
        $identities=@(foreach($processId in $Collector.Profiles[$prefix].Owned.Keys){
            [pscustomobject]@{Pid=[int]$processId;StartedUtc=[long]$Collector.Profiles[$prefix].Owned[$processId]}
        })
        if($identities.Count){$result[$prefix]=@{Generation=$sample.Generation;Identities=$identities}}
    }
    return $result
}
function _GetEccDiskWorkerSignature {
    param($Snapshot)
    (@(foreach($prefix in @($Snapshot.Keys|Sort-Object)){
        $entry=$Snapshot[$prefix]
        $prefix+'|'+$entry.Generation+'|'+(@($entry.Identities|ForEach-Object {([string]$_.Pid)+':'+$_.StartedUtc}|Sort-Object) -join ',')
    }) -join ';')
}
function _ResetEccDiskWorkerResources {
    param($Worker)
    # Keep the operation result and original exception independent of REC.
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='completed'
    try{
        $ErrorActionPreference='Stop'
        if($Worker.Resources){
            try{
                $Worker.Resources.Owner.Dispose() # Retain the whole bundle if cleanup throws.
                $Worker.Resources.Consumer.Dispose() # Also release an unattached consumer after StartTrace refusal.
            }finally{
                # Sample before dropping the last bundle reference; this finally
                # cannot replace the original disposal exception or imply release.
                try{$Worker.CleanupLossSources=@(_GetEccDiskLossSources $Worker.Resources)}catch{$Worker.CleanupLossSources=@()}
                try{$Worker.CleanupCapacitySources=@(_GetEccDiskCapacitySources $Worker.Resources $Worker.Measurement)}catch{$Worker.CleanupCapacitySources=@()}
            }
            $Worker.Resources=$null
        }
        $Worker.Measurement=$null;$Worker.Ownership=@();$Worker.Verified=@{}
    }catch{
        $classicOutcome=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{'failed'}
        throw
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('ProfileDiskWorker.psm1','Release the trace owner and consumer before resetting disk sampling','The worker could not confirm release of its trace resources. Keep the original owner for cleanup and verify capture status before starting another trace.',$classicStart,$classicOutcome)}
        }catch{}
    }
}
function _SetEccDiskWorkerFailure {
    param($Worker,[string]$Detail,[double]$Now)
    # Capture numeric evidence before cleanup releases the failed trace bundle.
    # These observations diagnose backlog; none authorizes a disk interval.
    _FinishEccDiskVerification $Worker 'failed' $Now
    $Worker.FailureContext=_GetEccDiskWorkerFailureContext $Worker $Now
    $Worker.FailureDetail=$Detail
    $Worker.FailureSequence++
    # Only known timing failures get a fast retry. Keep the conservative
    # cooldown for access, capacity, startup and unclassified failures.
    $delay=60
    if($Detail -match '^(Disk trace failed: Disk and lifetime events share a timestamp|Owned child appeared; rolling ownership baseline must restart\.$|Timed out verifying profile disk identities;|Continuous disk delivery did not advance within its deadline;|Disk window did not drain within its deadline;)'){
        $Worker.TransientFailures=[Math]::Min(5,1+[int]$Worker.TransientFailures)
        $delay=@(2,5,10,30,60)[$Worker.TransientFailures-1]
    }
    $Worker.Reconnecting=$true
    $Worker.Detail=$Detail;$Worker.FreshResult=$null;$Worker.PendingResult=$null;$Worker.NextStart=$Now+$delay
    $Worker.Phase='Unavailable'
    try{_ResetEccDiskWorkerResources $Worker}catch{$Worker.Phase='CleanupPending';$Worker.Detail+=' Cleanup pending: '+$_.Exception.Message}
}
function _GetEccDiskWorkerFailureContext {
    param($Worker,[double]$Now)
    $state=$null;$progress=$null;$boundary=$null
    if($Worker.Resources){
        try{$state=$Worker.Resources.Sink.Snapshot()}catch{}
        try{$progress=$Worker.Resources.Sink.SnapshotBufferProgress()}catch{}
        try{$boundary=$Worker.Measurement.BoundaryQpc}catch{}
    }
    $capacityAt=[Diagnostics.Stopwatch]::GetTimestamp()
    $capacity=@(_GetEccDiskCapacitySources $Worker.Resources $Worker.Measurement)
    $capacityMs=([Diagnostics.Stopwatch]::GetTimestamp()-$capacityAt)*1000.0/[Diagnostics.Stopwatch]::Frequency
    [pscustomobject]@{CapacitySources=$capacity;CapacityObservationMs=$capacityMs;Phase=[string]$Worker.Phase;StepGapMs=$Worker.StepGapMs;
        LastIntervalAgeMs=if($null -ne $Worker.LastIntervalAt){[Math]::Round([Math]::Max([double]0,$Now-$Worker.LastIntervalAt)*1000,1)}else{$null};
        BoundaryQpc=$boundary;LastEventQpc=$state.LastEventQpc;QueuedTransfers=$state.Transfers;
        PeakTransfers=$state.PeakTransfers;TransfersAtFailure=$state.TransfersAtFailure;
        BufferCallbacks=$progress.Callbacks;BuffersRead=$progress.BuffersRead;Verification=(_GetEccDiskVerificationSnapshot $Worker);LossSources=@(_GetEccDiskLossSources $Worker.Resources)}
}
function _FormatEccDiskWorkerFailureContext {
    param($Context)
    if($null -eq $Context){return ''}
    $parts=[Collections.Generic.List[string]]::new()
    $parts.Add('phase='+$Context.Phase)
    foreach($key in @('StepGapMs','LastIntervalAgeMs','BoundaryQpc','LastEventQpc','QueuedTransfers','PeakTransfers','TransfersAtFailure','BufferCallbacks','BuffersRead')){
        $value=$Context.$key
        $text=if($null -eq $value){'unknown'}else{[Convert]::ToString($value,[Globalization.CultureInfo]::InvariantCulture)}
        $parts.Add($key+'='+$text)
    }
    $v=$Context.Verification
    if($v){
        $parts.Add('identity refusal='+(_GetEccDiskVerificationReason $v.LastRefusal))
        $parts.Add('identity checks='+$v.Attempts+', refused='+$v.Refused+', verified='+$v.Verified+'/'+$v.Expected)
        $parts.Add('native error='+$(if($null -eq $v.LastNativeError){'unknown'}else{[string]$v.LastNativeError}))
    }
    foreach($source in $Context.LossSources){
        $latest=$source.latest;if(-not $latest){continue}
        $label=switch($source.source){'session_query'{'session query'}'session_flush'{'session flush'}'final_seal'{'final seal'}'cleanup_stop'{'cleanup stop'}'consumer_header'{'consumer header'}'correlation_buffer'{'direct correlation buffer'}}
        $observation=if($source.firstReportedLoss){$source.firstReportedLoss}else{$latest}
        $numbers=@(foreach($key in @('eventsLost','realTimeBuffersLost','logBuffersLost','headerBuffersLost','buffersRead','buffersWritten')){
            $value=$observation[$key];$display=if($key -eq 'eventsLost'){'EventsLost'}else{$key};$display+'='+$(if($null -eq $value){'unknown'}else{[string]$value})
        })
        $parts.Add($label+' latest status='+$latest.status+', '+$(if($source.firstReportedLoss){'retained reported loss: '}else{'observed counters: '})+($numbers -join ',')+', native error='+$(if($null -eq $latest.apiError){'unknown'}else{[string]$latest.apiError}))
    }
    foreach($entry in $Context.CapacitySources){if($entry.status -eq 'observed'){
        $p=$entry.snapshot
        $parts.Add('retained pre-clear '+$entry.source+' '+$p.category+' occupancy='+$(if($null -eq $p.occupancy){'unknown'}else{$p.occupancy})+'/'+$(if($null -eq $p.capacity){'unknown'}else{$p.capacity})+'; current cleared counts do not describe earlier pressure')
    }}
    return (' Context: '+($parts -join ';')+'.')
}
function Invoke-EccProfileDiskWorkerStep {
    param([hashtable]$SharedState,[hashtable]$Worker,[hashtable]$Snapshot)
    $ErrorActionPreference='Stop'
    $Worker.FreshResult=$null
    if($SharedState.StopMetricsWorker){return}
    $now=_GetEccDiskWorkerClock
    $Worker.StepGapMs=if($null -ne $Worker.LastStepAt){[Math]::Round([Math]::Max([double]0,$now-$Worker.LastStepAt)*1000,1)}else{$null}
    $Worker.LastStepAt=$now
    $signature=_GetEccDiskWorkerSignature $Snapshot
    try {
        if($Worker.Phase -eq 'CleanupPending'){
            # Cleanup retries belong to the original trace failure. Do not send
            # them through the outer failure path, which resamples its evidence
            # and restarts its backoff on every failed disposal attempt.
            try{
                _ResetEccDiskWorkerResources $Worker
                $Worker.Phase='Unavailable'
                if($Worker.FailureDetail){$Worker.Detail=$Worker.FailureDetail}
            }catch{
                if($Worker.FailureDetail){$Worker.Detail=$Worker.FailureDetail+' Cleanup pending: '+$_.Exception.Message}
            }
            return
        }
        if($Worker.Resources -and $signature -ne $Worker.Signature){
            _FinishEccDiskVerification $Worker 'discarded' $now
            _ResetEccDiskWorkerResources $Worker;$Worker.Phase='Idle';$Worker.PendingResult=$null
            $Worker.Reconnecting=($Snapshot.Count -gt 0)
            $Worker.NextStart=$now+2;$Worker.Detail='Profile ownership changed; restarting the disk baseline.';return
        }
        if(-not $Worker.Resources){
            if(-not $Snapshot.Count){$Worker.Phase='Idle';$Worker.Detail='No running profile has usable process identities.';return}
            if($Worker.AccessDenied){$Worker.Phase='Unavailable';$Worker.Detail=$Worker.FailureDetail;return}
            if($now -lt $Worker.NextStart){return}
            $Worker.Signature=$signature;$Worker.Started=$now;$Worker.Deadline=$now+12;$Worker.Verified=@{}
            $Worker.LastIntervalAt=$null;$Worker.FailureContext=$null;$Worker.FailureDetail='';$Worker.Verification=$null;$Worker.CleanupLossSources=@();$Worker.CleanupCapacitySources=@()
            $Worker.Resources=_NewEccDiskWorkerResources # Publish before native start/open/thread creation.
            $r=$Worker.Resources
            if(-not $r.Owner.TryStart()){
                if($Worker.SuspendOnAccessDenied -and $r.Owner.LastError -eq 5){$Worker.AccessDenied=$true}
                _SetEccDiskWorkerFailure $Worker $r.Owner.Detail $now
                if($Worker.AccessDenied){$Worker.Reconnecting=$false}
                return
            }
            $r.Owner.AttachConsumer($r.Consumer)
            if(-not $r.Consumer.TryOpenAndStart()){throw ('Disk reader unavailable: '+$r.Consumer.Failure)}
            $Worker.Phase='Warmup';$Worker.Detail='Verifying profile process identities for this disk window.'
            _StartEccDiskVerification $Worker $now
        }
        $r=$Worker.Resources
        if($r.Sink.Failed -or $r.Consumer.Failed){throw ('Disk trace failed: '+$r.Sink.Snapshot().Failure+' '+$r.Consumer.Failure)}
        if($Worker.Phase -eq 'Warmup'){
            if(-not $Worker.Verification){_StartEccDiskVerification $Worker $now} # Existing worker after a module reload.
            $v=$Worker.Verification;$v.Expected=0
            foreach($entry in $Snapshot.Values){$v.Expected+=@($entry.Identities).Count}
            $allVerified=$true;$profiles=[Collections.Generic.List[Ecc.DiskProfileOwnership]]::new()
            foreach($prefix in $Snapshot.Keys){
                $ids=[Collections.Generic.List[Ecc.DiskProcessIdentity]]::new()
                foreach($identity in $Snapshot[$prefix].Identities){
                    $key=([string]$identity.Pid)+':'+$identity.StartedUtc
                    if(-not $Worker.Verified.ContainsKey($key)){
                        $at=[Diagnostics.Stopwatch]::GetTimestamp();$v.Attempts++;$reason='none';$code=$null
                        try{
                        # Preserve both probes: the outer check compares normalized
                        # profile creation; correlation then protects its own trace
                        # lifetime across a second live-object observation.
                        $observation=$r.Probe.Read($identity.Pid)
                        if($null -eq $observation){$reason='probe_no_result'}
                        elseif(-not $observation.Valid){$reason='probe_unavailable';if($observation.Error -ne 0){$code=$observation.Error}}
                        elseif(($observation.StartedUtc-($observation.StartedUtc % 10L)) -ne $identity.StartedUtc){$reason='creation_mismatch'}
                        if($observation.Valid -and ($observation.StartedUtc-($observation.StartedUtc % 10L)) -eq $identity.StartedUtc){
                            $detail=''
                            if($r.Sink.PSObject.Methods['ObserveProcessCreation']){
                                $check=$r.Sink.ObserveProcessCreation($identity.Pid,$observation.StartedUtc,$r.Probe)
                                $accepted=$check.Accepted;$reason=$check.Reason;$code=$check.NativeError
                            }else{
                                # Loaded CLR types cannot be replaced by a UI reload.
                                # Retain their original Boolean guard and unknown code.
                                $accepted=$r.Sink.TryVerifyProcessCreation($identity.Pid,$observation.StartedUtc,$r.Probe,[ref]$detail)
                                $reason=if($accepted){'verified'}else{'legacy_refusal'}
                            }
                            if($accepted){
                                $Worker.Verified[$key]=[Ecc.DiskProcessIdentity]::new($identity.Pid,$observation.StartedUtc)
                            }
                        }
                        }catch{$reason='probe_exception';$code=$null;throw}finally{
                            $v.ExecutionMs+=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency
                            if($reason -ne 'none' -and $reason -ne 'verified'){$v.Refused++;$v.LastRefusal=$reason;$v.LastNativeError=$code}
                            $v.Verified=$Worker.Verified.Count
                        }
                    }
                    if($Worker.Verified.ContainsKey($key)){$ids.Add($Worker.Verified[$key])}else{$allVerified=$false}
                }
                $profiles.Add([Ecc.DiskProfileOwnership]::new($prefix,$Snapshot[$prefix].Generation,$ids.ToArray()))
            }
            if($allVerified){
                _FinishEccDiskVerification $Worker 'verified' $now
                $Worker.Ownership=$profiles.ToArray()
                if($Worker.Continuous){
                    $Worker.Measurement=[Ecc.ContinuousProfileDiskCapture]::new($r.Owner,$r.Sink,$Worker.Ownership,[Diagnostics.Stopwatch]::GetTimestamp())
                    $Worker.Phase='Continuous';$Worker.Deadline=$now+12;$Worker.Detail='Waiting for a delivered continuous disk interval.'
                }else{
                    $Worker.Measurement=_NewEccDiskWorkerMeasurement $r $Worker.Ownership
                    $Worker.Phase='Measuring';$Worker.Detail='Measuring a finite physical disk window (4 seconds).'
                }
                $Worker.Started=$now
            }elseif($now -ge $Worker.Deadline){throw 'Timed out verifying profile disk identities; no rates published.'}
        }elseif($Worker.Phase -eq 'Continuous'){
            # Generate a kernel thread event even on an otherwise idle machine.
            # Its delivered QPC stamp advances the reader; elapsed time alone does not.
            [Ecc.DiskTraceConsumer]::RequestProgress()
            [void]$r.Owner.ObserveFlush()
            $result=$null
            if($Worker.Measurement.TryComplete($Worker.Ownership,[ref]$result)){
                $Worker.LastIntervalAt=_GetEccDiskWorkerClock
                $Worker.FreshResult=$result;$Worker.Deadline=$now+12;$Worker.Detail=$result.Detail
            }elseif($now -ge $Worker.Deadline){throw 'Continuous disk delivery did not advance within its deadline; restarting the baseline.'}
        }elseif($Worker.Phase -in @('Measuring','Draining')){
            if($Worker.Phase -eq 'Measuring' -and $now-$Worker.Started -lt 4){return}
            if($Worker.Phase -eq 'Measuring'){$Worker.Phase='Draining';$Worker.Deadline=$now+12}
            if(-not $r.Owner.TryDrainTransport(0)){
                $Worker.Detail='Waiting for final disk events and trace statistics.'
                if($now -ge $Worker.Deadline){throw 'Disk window did not drain within its deadline; no rates published.'}
                return
            }
            $result=$Worker.Measurement.Complete($Worker.Ownership)
            $Worker.LastIntervalAt=_GetEccDiskWorkerClock
            $Worker.PendingResult=$result
            _ResetEccDiskWorkerResources $Worker # Never authorize a new session before cleanup succeeds.
            if(-not $result.Certified){_SetEccDiskWorkerFailure $Worker $result.Detail $now;return}
            $Worker.FreshResult=$result;$Worker.PendingResult=$null;$Worker.Phase='Idle';$Worker.NextStart=$now+2
            $Worker.Detail='Verified finite disk window; gaps between windows remain unmeasured.'
        }
    }catch{
        $detail=$_.Exception.Message
        if($Worker.Phase -eq 'Continuous' -and $_.Exception -is [System.Management.Automation.MethodInvocationException]){
            $detail=$_.Exception.GetBaseException().Message
        }
        _SetEccDiskWorkerFailure $Worker $detail $now
    }
    finally{
        if($Worker.Phase -in @('Unavailable','CleanupPending')){_PublishEccDiskLoss $SharedState $Worker}
        if($Worker.Phase -in @('Unavailable','CleanupPending') -and ($null -eq $Worker.DiskHealth -or $Worker.DiskHealth.FailureSequence -ne $Worker.FailureSequence)){
            _ObserveEccDiskIntervalPhase $SharedState $Worker
            if($Worker.DiskHealth){$Worker.DiskHealth.FailureSequence=$Worker.FailureSequence}
        }
        _PublishEccDiskVerification $SharedState $Worker
        # Opening a trace does not prove that a usable interval was delivered.
        if($Worker.FreshResult -and $Worker.FreshResult.Certified -and (!$Worker.FreshResult.Observation -or $Worker.FreshResult.Observation.AccountingComplete)){
            $Worker.Reconnecting=$false;$Worker.TransientFailures=0
        }
        $reconnecting=($Worker.Reconnecting -and $Snapshot.Count -gt 0)
        $retrySeconds=if($reconnecting -and !$Worker.Resources){[int][Math]::Ceiling([Math]::Max(0.0,$Worker.NextStart-$now))}else{0}
        $status=[pscustomobject]@{Phase=$Worker.Phase;Detail=$Worker.Detail;Seconds=_GetEccDiskWorkerClock;LastWarningOutcome=$Worker.LastWarningOutcome;
            Reconnecting=$reconnecting;RetrySeconds=$retrySeconds;AccessDenied=[bool]$Worker.AccessDenied;
            OwnsResources=($null -ne $Worker.Resources);FiniteWindowCertified=($null -ne $Worker.FreshResult -and -not $Worker.Continuous);ContinuousIntervalsCertified=($null -ne $Worker.FreshResult -and $Worker.Continuous);
            Verification=(_GetEccDiskVerificationSnapshot $Worker);IntervalHealth=$Worker.LastIntervalHealth;FailureContext=if($Worker.Phase -in @('Unavailable','CleanupPending')){$Worker.FailureContext}else{$null}}
        # Registration can change during a probe or cleanup. Standalone callers
        # without a registry retain the original direct step API.
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if(-not $SharedState.ContainsKey('ProfileDiskWorker') -or [object]::ReferenceEquals($SharedState.ProfileDiskWorker,$Worker)){
                $SharedState['_MetricProfileDiskStatus']=$status
            }
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        if($Worker.Phase -in @('Unavailable','CleanupPending') -and ($Worker.Warning -ne $Worker.Detail -or ($now-$Worker.WarningAt -ge 60 -and (!$Worker.AccessDenied -or $Worker.Resources)))){
            # Throttle attempts even if a sink accepts a line and then throws.
            # The committed measurement and cleanup status stay authoritative.
            $Worker.Warning=$Worker.Detail;$Worker.WarningAt=$now
            $outcome='Unavailable'
            try {
                if($null -ne $SharedState.LogQueue){
                    $context=_FormatEccDiskWorkerFailureContext $Worker.FailureContext
                    [void]$SharedState.LogQueue.Enqueue('['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+'][WARN][GUI] Profile drive metrics: '+$Worker.Detail+$context)
                    $outcome='Queued'
                }
            } catch { $outcome='Failed' }
            $Worker.LastWarningOutcome=$outcome
            $status.LastWarningOutcome=$outcome
        }
    }
}
function Merge-EccProfileDiskSamples {
    param($Samples,$Worker,[hashtable]$SharedState=$null)
    $ErrorActionPreference='Stop'
    $result=$Worker.FreshResult
    if($result){$mergeAt=[Diagnostics.Stopwatch]::GetTimestamp();$startedAtUtc=[datetime]::UtcNow.ToString('o');$counts=@{Valid=0;Unavailable=0;Ambiguous=0;Baseline=0;Stopped=0;MissingFrames=0;GenerationMismatches=0;RootQualityOverrides=0}}
    $frames=@{};if($Worker.FreshResult){foreach($frame in $Worker.FreshResult.Frames){$frames[$frame.Prefix]=$frame}}
    $now=[Ecc.PerformanceHistory]::NowSeconds
    foreach($prefix in @($Samples.Keys)){
        $sample=$Samples[$prefix];$frame=$frames[$prefix]
        $rootQuality=$sample.Find('ram.working_set.bytes').Quality
        if($result){
            # Stopped profiles have no active disk measurement to deliver.
            if(-not $frame){if($rootQuality -ne [Ecc.ReadingQuality]::Stopped){$counts.MissingFrames++}}
            elseif($frame.Generation -ne $sample.Generation){$counts.GenerationMismatches++}
        }
        $readings=[Collections.Generic.List[Ecc.MetricReading]]::new()
        foreach($reading in $sample.Readings){if($reading.Name -notin @('disk.read.bytes_per_second','disk.write.bytes_per_second')){$readings.Add($reading)}}
        $quality=if($rootQuality -eq [Ecc.ReadingQuality]::Stopped){[Ecc.ReadingQuality]::Stopped}
            elseif($Worker.Phase -in @('Unavailable','CleanupPending')){[Ecc.ReadingQuality]::Unavailable}else{[Ecc.ReadingQuality]::Baseline}
        $read=$null;$write=$null;$source=$now;$intervalStart=$null
        if($frame -and $frame.Generation -eq $sample.Generation){
            $quality=[Enum]::Parse([Ecc.ReadingQuality],$frame.State.ToString());$source=$frame.EndSeconds
            $read=$frame.ReadBytesPerSecond;$write=$frame.WriteBytesPerSecond
            if($quality -eq [Ecc.ReadingQuality]::Valid){$intervalStart=$frame.StartSeconds}
        }
        if($rootQuality -in @([Ecc.ReadingQuality]::Unavailable,[Ecc.ReadingQuality]::Ambiguous)){
            if($result){$counts.RootQualityOverrides++}
            $quality=$rootQuality;$read=$null;$write=$null;$source=$now;$intervalStart=$null
        }
        if([Ecc.MetricReading].GetField('IntervalStartSeconds')){
            $readings.Add([Ecc.MetricReading]::new('disk.read.bytes_per_second',$read,$quality,$source,$intervalStart))
            $readings.Add([Ecc.MetricReading]::new('disk.write.bytes_per_second',$write,$quality,$source,$intervalStart))
        }else{
            # A UI-only reload cannot replace already loaded CLR types. Keep old
            # processes safe until a full launch loads the interval-aware model.
            $readings.Add([Ecc.MetricReading]::new('disk.read.bytes_per_second',$read,$quality,$source))
            $readings.Add([Ecc.MetricReading]::new('disk.write.bytes_per_second',$write,$quality,$source))
        }
        $Samples[$prefix]=[Ecc.PerformanceSample]::new([datetime]::UtcNow,[Math]::Max($now,$sample.Seconds),$sample.Generation,$readings.ToArray())
        if($result){$counts[$quality.ToString()]++}
    }
    $Worker.FreshResult=$null # Each completed physical measurement is published once.
    if($result){
        # This is worker-side sample projection, not UI application or history
        # acceptance. Existing generation/root-quality guards above own truth.
        $observation=$result.Observation
        $facts=@{Scope='interval';Transport=if($result.Certified){'delivered'}else{'uncertified'};AccountingComplete=if($observation){$observation.AccountingComplete}else{$null};
            IntervalConsumed=if($observation){$observation.IntervalConsumed}else{$null};UnknownCompletions=if($observation){$observation.UnknownCompletions}else{$null};
            OwnedUnresolvedCompletions=if($observation){$observation.OwnedUnresolvedCompletions}else{$null};ExcludedUnrelatedCompletions=if($observation){$observation.ExcludedUnrelatedCompletions}else{$null};
            StartSeconds=$result.StartSeconds;EndSeconds=$result.EndSeconds;CorrelationExecutionMs=$result.CorrelationExecutionMs;AccountingExecutionMs=$result.AccountingExecutionMs;
            MergeExecutionMs=([Diagnostics.Stopwatch]::GetTimestamp()-$mergeAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;StartedAtUtc=$startedAtUtc;EndedAtUtc=[datetime]::UtcNow.ToString('o')}
        foreach($key in $counts.Keys){$facts[$key]=$counts[$key]}
        $facts.Reason=if(-not $result.Certified){'transport_unavailable'}elseif($counts.RootQualityOverrides){'root_quality_blocked'}elseif($counts.GenerationMismatches){'generation_changed'}elseif($counts.MissingFrames){'frame_missing'}
            elseif($observation -and -not $observation.AccountingComplete){'attribution_gap'}elseif($counts.Unavailable -or $counts.Ambiguous){'frame_unavailable'}elseif($counts.Baseline){'profile_baseline'}elseif(-not $observation){'accounting_unknown'}else{'complete'}
        $facts.State=if($facts.Reason -ne 'complete'){'limited'}elseif($counts.Valid -gt 0){'healthy'}else{'inactive'}
        $observerAt=[Diagnostics.Stopwatch]::GetTimestamp()
        try{_ObserveEccDiskIntervalHealth $SharedState $Worker $facts}catch{}finally{if($Worker.DiskHealth){$Worker.DiskHealth.LastObserverExecutionMs=([Diagnostics.Stopwatch]::GetTimestamp()-$observerAt)*1000.0/[Diagnostics.Stopwatch]::Frequency}} # Diagnostics cannot replay the consumed FreshResult.
    }
    return $Samples
}
function Invoke-EccProfileDiskCollection {
    param($SharedState,$Collector,$Samples,$Worker=$SharedState.ProfileDiskWorker)
    if(-not $Worker -or -not [object]::ReferenceEquals($SharedState.ProfileDiskWorker,$Worker)){return $Samples}
    $snapshot=_GetEccDiskWorkerSnapshot $Collector $Samples
    Invoke-EccProfileDiskWorkerStep $SharedState $worker $snapshot
    Merge-EccProfileDiskSamples $Samples $worker $SharedState
}
function Complete-EccProfileDiskWorker {
    param([hashtable]$SharedState,$Worker=$SharedState.ProfileDiskWorker)
    $ErrorActionPreference='Stop'
    if(-not $worker){return}
    _FinishEccDiskVerification $worker 'cancelled' (_GetEccDiskWorkerClock)
    _PublishEccDiskVerification $SharedState $worker
    while($worker.Resources){
        try{_ResetEccDiskWorkerResources $worker}catch{
            $worker.Phase='CleanupPending';$worker.Detail=$_.Exception.Message
            if($worker.Warning -ne $worker.Detail){
                $worker.Warning=$worker.Detail
                try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[ERROR][Shutdown] Waiting for profile disk trace cleanup: '+$worker.Detail)}}catch{}
            }
            Start-Sleep -Milliseconds 250
        }
    }
    _PublishEccDiskLoss $SharedState $worker # Shutdown owns this release boundary too; it is not interval recovery.
    $worker.Phase='Stopped';$worker.FreshResult=$null;$worker.PendingResult=$null
    _ObserveEccDiskIntervalPhase $SharedState $worker 'worker_stop'
    # A replacement can register while Dispose or a retry is in progress.
    # Hold the synchronized table only for the final identity check and write.
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if([object]::ReferenceEquals($worker,$SharedState.ProfileDiskWorker)){
            $SharedState['_MetricProfileDiskStatus']=[pscustomobject]@{Phase='Stopped';Detail='Owned profile disk tracing stopped.';OwnsResources=$false;FiniteWindowCertified=$false;ContinuousIntervalsCertified=$false;IntervalHealth=$worker.LastIntervalHealth}
        }
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
Export-ModuleMember -Function New-EccProfileDiskWorker,Invoke-EccProfileDiskCollection,Invoke-EccProfileDiskWorkerStep,Merge-EccProfileDiskSamples,Complete-EccProfileDiskWorker
