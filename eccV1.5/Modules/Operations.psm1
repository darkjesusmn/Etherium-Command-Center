$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot 'UiTheme.psm1')
# One service per ECC application, retained across UI reloads in SharedState.
Import-Module (Join-Path $PSScriptRoot 'DiagnosticPolicy.psm1')
Add-Type -AssemblyName System.Windows.Forms,System.Drawing
if(-not ('Ecc.OperationManager' -as [type])) {
    Add-Type -LiteralPath (Join-Path $PSScriptRoot 'Operations.cs') -ReferencedAssemblies @(
        'System.Windows.Forms','System.Drawing','System.Core',
        [System.Management.Automation.PowerShell].Assembly.Location
    )
}
# Imports may create separate module instances. The UI runspace owns one service reference.
# Worker runspaces have their own globals and never inherit the UI owner.
if(-not (Get-Variable -Name __EccOperationUiState -Scope Global -ErrorAction SilentlyContinue)){$global:__EccOperationUiState=$null}
function Initialize-EccOperations {
    param([hashtable]$SharedState,[Windows.Forms.Form]$Owner)
    if(-not $SharedState.ContainsKey('EccOperations')) {
        $SharedState.EccOperations=[hashtable]::Synchronized(@{
            Manager=[Ecc.OperationManager]::new(2,16,$SharedState);View=$null;Owner=$null;Reported=@{};Stages=@{};Reveal=$null;Callbacks=@{};Batches=@{};Timer=$null
        })
    }
    $global:__EccOperationUiState=$SharedState.EccOperations
    $state=$global:__EccOperationUiState
    if($state.Timer){$state.Timer.Stop();$state.Timer.Dispose()}
    if($state.View){$state.View.Dispose()}
    $state.Owner=$Owner; $state.Reveal=$null
    $state.View=[Ecc.OperationView]::new($state.Manager,$Owner.BackColor,[Drawing.Color]::Gainsboro)
    $state.SharedState=$SharedState
    $state.Timer=[Windows.Forms.Timer]::new();$state.Timer.Interval=250
    $state.Timer.Add_Tick({Update-EccOperations})
    $state.Timer.Start()
}
function Connect-EccOperationView {
    param([Windows.Forms.Control]$HostControl,[scriptblock]$Reveal,[Windows.Forms.ToolStripStatusLabel]$Statistics)
    if(-not $global:__EccOperationUiState){throw 'ECC operations were not initialized.'}
    $view=$global:__EccOperationUiState.View
    if($HostControl -is [Windows.Forms.StatusStrip]){$view.AttachToStatusStrip($HostControl,$Statistics)}
    else{$view.Dock='Bottom';$HostControl.Controls.Add($view)}

    $global:__EccOperationUiState.Reveal=$Reveal
}
function Write-EccOperationLog {
    param([string]$Message,[string]$Level='INFO',[switch]$DebugOnly)
    if($DebugOnly -and $Level -notin @('WARN','ERROR')){
        if(-not (Test-EccHumanDebugEnabled $global:__EccOperationUiState.SharedState.Settings)){return}
        $Level='DEBUG'
    }
    # Admission/worker/callback state may already be committed. A missing or
    # throwing notice queue must not turn that work into a new failed admission.
    [void](Write-EccDiagnosticQueue $global:__EccOperationUiState.SharedState Operations $Message $Level)
}
function Show-EccOperations {
    if($global:__EccOperationUiState -and $global:__EccOperationUiState.View -and -not $global:__EccOperationUiState.View.IsDisposed) {
        if($global:__EccOperationUiState.Reveal){& $global:__EccOperationUiState.Reveal}
    }
}
function Request-EccOperationCancel {
    param([string]$Id)
    if($global:__EccOperationUiState){return $global:__EccOperationUiState.Manager.Cancel($Id)}
    return $false
}
function Start-EccOperation {
    param([string]$Name,[string]$ResourceKey,[scriptblock]$Worker,[hashtable]$Arguments,[switch]$CanCancel,
        [scriptblock]$OnCompleted,[Windows.Forms.Control]$Owner,[scriptblock]$OnDiscarded,[switch]$DebugOnlyLog,[hashtable]$AdmissionReceipt)
    if(-not $global:__EccOperationUiState){throw 'ECC operations were not initialized.'}
    # Each invocation owns its first optional publication failure. Callers using
    # a receipt report it at their UI owner; other callers receive one safe WARN.
    # Neither route replays admission or changes the manager's committed decision.
    $admissionObserverFailure=$null
    if($global:__EccOperationUiState.Callbacks.Count -ge 64){
        $rejected=[Ecc.OperationAdmission]::new();$rejected.Reason='Too many results are waiting to be displayed. Wait for ECC to catch up.'
        if($AdmissionReceipt){$AdmissionReceipt.DecisionKnown=$true;$AdmissionReceipt.Accepted=$false;$AdmissionReceipt.Admission=$rejected}
        try{Show-EccOperations;$global:__EccOperationUiState.View.SetNotice($rejected.Reason)}catch{if($AdmissionReceipt){$AdmissionReceipt.ObserverFailure=$_}else{if(-not $admissionObserverFailure){$admissionObserverFailure=$_};$global:__EccOperationUiState.LastAdmissionObserverFailure=$admissionObserverFailure}};if(-not $AdmissionReceipt -and $admissionObserverFailure){Write-EccOperationLog 'ECC did not admit this operation and could not update its refusal display. Existing operation ownership remains unchanged.' WARN};return $rejected
    }
    $parent=if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::CurrentId}else{''}
    if($AdmissionReceipt){$AdmissionReceipt.ManagerEntered=$true}
    $admission=$global:__EccOperationUiState.Manager.Submit($Name,$ResourceKey,$Worker.ToString(),$Arguments,[bool]$CanCancel,$parent)
    # Admission is committed independently of optional UI/report publication.
    if($AdmissionReceipt){$AdmissionReceipt.DecisionKnown=$true;$AdmissionReceipt.Accepted=[bool]$admission.Accepted;$AdmissionReceipt.Operation=$admission.Operation;$AdmissionReceipt.Admission=$admission}
    # A resource refusal can return the existing job. Its owner's log policy stays intact.
    if($admission.Accepted -and $admission.Operation){$admission.Operation.DebugOnlyLog=[bool]$DebugOnlyLog}
    try{if($admission.Accepted -and ('Ecc.Diagnostics' -as [type])){[Ecc.Diagnostics]::ManagedOperation($admission.Operation.Id,$parent,'Queued')}}catch{if($AdmissionReceipt){$AdmissionReceipt.ObserverFailure=$_}else{if(-not $admissionObserverFailure){$admissionObserverFailure=$_};$global:__EccOperationUiState.LastAdmissionObserverFailure=$admissionObserverFailure}}
    if($admission.Accepted -and ($OnCompleted -or $OnDiscarded)){$global:__EccOperationUiState.Callbacks[$admission.Operation.Id]=@{Action=$OnCompleted;Discard=$OnDiscarded;Owner=$Owner;Operation=$admission.Operation}}
    if($AdmissionReceipt){$AdmissionReceipt.CallbackRegistered=([bool]($admission.Accepted -and ($OnCompleted -or $OnDiscarded)))}
    try{Show-EccOperations}catch{if($AdmissionReceipt){if(-not $AdmissionReceipt.ObserverFailure){$AdmissionReceipt.ObserverFailure=$_}}else{if(-not $admissionObserverFailure){$admissionObserverFailure=$_};$global:__EccOperationUiState.LastAdmissionObserverFailure=$admissionObserverFailure}}
    try{if($admission.Operation){$global:__EccOperationUiState.View.SelectOperation($admission.Operation.Id)}}catch{if($AdmissionReceipt){if(-not $AdmissionReceipt.ObserverFailure){$AdmissionReceipt.ObserverFailure=$_}}else{if(-not $admissionObserverFailure){$admissionObserverFailure=$_};$global:__EccOperationUiState.LastAdmissionObserverFailure=$admissionObserverFailure}}
    try{
    if($admission.Accepted){
        $details=if($global:__EccOperationUiState.Manager.DebugEnabled){" operation=$($admission.Operation.Id) parentSpan=$parent"}else{''}
        Write-EccOperationLog "${Name}: Queued.$details" -DebugOnly:$DebugOnlyLog
    }
    if(-not $admission.Accepted){
        $global:__EccOperationUiState.View.SetNotice($admission.Reason)
        Write-EccOperationLog "${Name}: $($admission.Reason)" WARN
    }
    }catch{if($AdmissionReceipt){if(-not $AdmissionReceipt.ObserverFailure){$AdmissionReceipt.ObserverFailure=$_}}else{if(-not $admissionObserverFailure){$admissionObserverFailure=$_};$global:__EccOperationUiState.LastAdmissionObserverFailure=$admissionObserverFailure}}
    if(-not $AdmissionReceipt -and $admissionObserverFailure){
        $message=if($admission.Accepted){'ECC admitted this operation, but admission tracking or display encountered a problem. Work was not replayed; check the operation result before repeating it.'}else{'ECC did not admit this operation and could not update its refusal display. Existing operation ownership remains unchanged.'}
        Write-EccOperationLog $message WARN
    }
    return $admission
}
function _CleanupDispatchFailureKind($Failure) {
    if(-not $Failure){return 'none'}
    $cause=$Failure.Exception.GetBaseException()
    if($cause -is [OperationCanceledException]){return 'cancelled'}
    if($cause -is [UnauthorizedAccessException]){return 'access_denied'}
    if($cause -is [IO.IOException]){return 'io'}
    if($cause -is [InvalidOperationException]){return 'invalid_operation'}
    return 'other'
}
function _RecordCleanupDispatch {
    param([hashtable]$State,[hashtable]$Slot,[string]$Transition)
    # At most requested/failed/waiting/returned per transaction. The UI owner
    # updates counters between events; healthy polling never becomes a producer.
    $event=$null
    try{
        $health=$Slot.UiDispatchHealth
        # Partial finalization can leave a Released flag under a matching root.
        # Preserve that registry uncertainty, but never re-emit an old boundary.
        foreach($prior in $health.Events){if($prior.Transition -eq $Transition){return}}
        $event=@{Transition=$Transition;StartedUtc=$health.StartedUtc;AtUtc=$health.LastAtUtc;ElapsedMs=$health.ElapsedMs;ExecutionMs=$health.ExecutionMs;RetryWaitAndOtherMs=[math]::Max(0,$health.ElapsedMs-$health.ExecutionMs);Attempts=$health.Attempts;Failures=$health.Failures;RetainedReturns=$health.RetainedReturns;LastFailureType=$health.LastFailureType;RootMatches=$health.RootMatches;SlotReportsReleased=$health.SlotReportsReleased;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;RecAttempted=$false}
        $health.Events.Add($event)
        if(Test-EccHumanDebugEnabled $State.Settings){[void](Write-EccDiagnosticQueue $State Operations ('ECC UI cleanup dispatcher observed {0} while calling the cleanup completion owner. It restores host resources and reports the existing removal result; it does not repeat file removal. Matching transaction remains={1}, slot reports released={2}; these observations do not independently verify native resource release or screen application. Calling UI thread={3}, attempts={4}, failed calls={5}, retained returns={6}, last failure category={7}; started UTC={8:o}, observed UTC={9:o}, execution={10:N2}ms, retry wait/other elapsed={11:N2}ms, total={12:N2}ms. Worker queue wait, screen application and layout are unmeasured; cleanup owner={13}.' -f $Transition,$event.RootMatches,$event.SlotReportsReleased,$event.Thread,$event.Attempts,$event.Failures,$event.RetainedReturns,$event.LastFailureType,$event.StartedUtc,$event.AtUtc,$event.ExecutionMs,$event.RetryWaitAndOtherMs,$event.ElapsedMs,$Slot.Id) DEBUG)}
    }catch{} # Evidence must not replace the functional or completion error.
    # Explicit recording remains independent even if the human queue just failed.
    try{if($event -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){$event.RecAttempted=$true;[Ecc.Diagnostics]::LogCleanupDispatch($Slot.Id,$Transition,$event.LastFailureType,$event.StartedUtc,$event.AtUtc,$event.ExecutionMs,$event.ElapsedMs,$event.RetryWaitAndOtherMs,$event.Attempts,$event.Failures,$event.RetainedReturns,$event.RootMatches,$event.SlotReportsReleased,$event.Thread)}}catch{}
}
function _WriteCleanupDispatchNotice {
    param([hashtable]$State,[string]$Message,[string]$Level)
    # Admission is not delivery. A failed queue gets one safe host fallback;
    # never feed its original error text back through the failing producer.
    $notice=@{QueueOutcome=(Write-EccDiagnosticQueue $State Operations $Message $Level);HostReturned=$false}
    if($notice.QueueOutcome -ne 'Queued'){try{Write-Host ('['+$Level+'][Operations] '+$Message);$notice.HostReturned=$true}catch{}}
    return $notice
}
function _UpdateCleanupUiCompletion {
    param([hashtable]$State,[hashtable]$Slot)
    # The existing UI timer is the dispatcher, not a new cleanup owner. Keep the
    # exact root/Released observations; never adopt a changed owner or relabel the
    # worker result when this callback or its notice fails after partial effects.
    if(-not $Slot.UiDispatchHealth){
        $Slot.UiDispatchClock=[Diagnostics.Stopwatch]::StartNew()
        $Slot.UiDispatchHealth=@{StartedUtc=[datetime]::UtcNow;LastAtUtc=[datetime]::UtcNow;State='requested';Attempts=0;Failures=0;RetainedReturns=0;LastFailureType='none';ExecutionMs=0.0;ElapsedMs=0.0;RootMatches=[object]::ReferenceEquals($State.LogCleanupTransaction,$Slot);SlotReportsReleased=[bool]$Slot.Released;Events=[Collections.Generic.List[object]]::new();FailureNotice=$null;RecoveryNotice=$null}
        $State.LastLogCleanupDispatchHealth=$Slot.UiDispatchHealth
        _RecordCleanupDispatch $State $Slot requested
    }
    $health=$Slot.UiDispatchHealth;$health.Attempts++;$watch=[Diagnostics.Stopwatch]::StartNew();$failure=$null
    try{& $Slot.UiCompletion|Out-Null}catch{$failure=$_}
    finally{$watch.Stop();$health.ExecutionMs+=$watch.Elapsed.TotalMilliseconds}
    $health.RootMatches=[object]::ReferenceEquals($State.LogCleanupTransaction,$Slot);$health.SlotReportsReleased=[bool]$Slot.Released
    $health.LastAtUtc=[datetime]::UtcNow;$health.ElapsedMs=$Slot.UiDispatchClock.Elapsed.TotalMilliseconds
    if($failure){
        if(-not $Slot.UiDispatchFirstFailure){$Slot.UiDispatchFirstFailure=$failure}
        $Slot.UiDispatchLastFailure=$failure;$State.LastLogCleanupDispatchFailure=$failure
        # Set private provenance and the established five-second deadline BEFORE
        # any publication. Repeated errors stay quiet and cannot escape the timer
        # just because their notice queue/host is unavailable. Keep the legacy
        # private CompletionError string, but never serialize it in new evidence.
        $Slot.CompletionError='Could not finish/display log cleanup: '+$failure.Exception.Message
        $Slot.NextUiAttempt=[datetime]::UtcNow.AddSeconds(5)
        $health.Failures++;$health.LastFailureType=_CleanupDispatchFailureKind $failure;$health.State='failed'
        if($health.Failures -eq 1){
            _RecordCleanupDispatch $State $Slot failed
            $meaning=if($health.RootMatches -and -not $health.SlotReportsReleased){'The same cleanup transaction remains owned; ECC will retry completion after the existing delay.'}elseif($health.SlotReportsReleased){'The cleanup slot already reports released; this notice does not undo that result.'}else{'The cleanup transaction owner changed or is absent; resource release is unconfirmed and ECC has not adopted another owner.'}
            $health.FailureNotice=_WriteCleanupDispatchNotice $State ('ECC could not finish a cleanup completion callback on its UI dispatcher. '+$meaning+' The file-removal result is unchanged; screen changes may be partial.') WARN
        }
    }elseif($health.RootMatches -and -not $health.SlotReportsReleased){
        $health.State='waiting';$health.RetainedReturns++
        if($health.RetainedReturns -eq 1){_RecordCleanupDispatch $State $Slot waiting}
    }else{
        $health.State='returned';_RecordCleanupDispatch $State $Slot returned
        if($health.Failures -and -not $health.RecoveryNotice){$health.RecoveryNotice=_WriteCleanupDispatchNotice $State ('ECC cleanup UI dispatcher returned after an earlier callback failure. Matching transaction remains={0}, slot reports released={1}. The original file-removal result is retained; native resource release and screen application remain separate observations.' -f $health.RootMatches,$health.SlotReportsReleased) INFO}
    }
    if(-not $health.RootMatches){$Slot.UiDispatchClock.Stop()}
}
function _GetEccBatchDispatchFailureKind($Failure) {
    if(-not $Failure){return 'none'}
    try{
        $cause=$Failure.Exception.GetBaseException()
        if($cause -is [OperationCanceledException]){return 'cancelled'}
        if($cause -is [UnauthorizedAccessException]){return 'access_denied'}
        if($cause -is [IO.IOException]){return 'io'}
        if($cause -is [InvalidOperationException]){return 'invalid_operation'}
    }catch{} # A malformed optional cause cannot break dispatch bookkeeping.
    return 'other'
}
function _RecordEccOperationBatchDispatch {
    param([hashtable]$State,[hashtable]$Batch,[hashtable]$Receipt)
    $event=$null;$health=$null
    try{
        # One scalar owner per admitted batch, plus the last visited owner in
        # shared state after retirement. No entry/name/error/control references
        # or shared-state back reference enter this bounded health history.
        if(-not $Batch.DispatchEvidence){$Batch.DispatchEvidence=@{Id=[guid]::NewGuid().ToString('N');Attempts=0L;Returned=0L;Failures=0L;ViewFailures=0L;LogFailures=0L;LogUnavailable=0L;Blocked=$false;LastEvidenceTick=0L;LastSlowTick=0L;Revision=0L;Dropped=0L;Events=[Collections.Generic.List[hashtable]]::new()}}
        $health=$Batch.DispatchEvidence;$health.Attempts++;$health.LastReceipt=$Receipt
        $State.SharedState.LastOperationBatchDispatchHealth=$health
        if($Receipt.ViewOutcome -eq 'failed'){$health.ViewFailures++}
        if($Receipt.LogOutcome -eq 'Failed'){$health.LogFailures++}elseif($Receipt.LogOutcome -eq 'Unavailable'){$health.LogUnavailable++}
        $tick=[Diagnostics.Stopwatch]::GetTimestamp();$transition=''
        if($Receipt.DispatchReturned){
            $health.Returned++
            if($health.Blocked){$health.Blocked=$false;$transition='returned_after_failure'}
            elseif($Receipt.ElapsedMs -ge 45 -and ($health.LastSlowTick -eq 0 -or ($tick-$health.LastSlowTick)/[Diagnostics.Stopwatch]::Frequency -ge 30)){$transition='slow';$health.LastSlowTick=$tick}
        }else{
            $health.Failures++
            if(-not $health.Blocked){$health.Blocked=$true;$transition='failed'}
            elseif(($tick-$health.LastEvidenceTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='summary'}
        }
        if(-not $transition){return}
        $health.LastEvidenceTick=$tick;$health.Revision++
        $event=@{Revision=$health.Revision;Transition=$transition;StartedUtc=$Receipt.StartedUtc;EndedUtc=$Receipt.EndedUtc;DispatchReturned=$Receipt.DispatchReturned;DispatchError=$Receipt.DispatchError;ViewOutcome=$Receipt.ViewOutcome;LogOutcome=$Receipt.LogOutcome;ElapsedMs=$Receipt.ElapsedMs;DispatchMs=$Receipt.DispatchMs;ViewNoticeMs=$Receipt.ViewNoticeMs;ErrorLogMs=$Receipt.ErrorLogMs;Thread=$Receipt.Thread;Attempts=$health.Attempts;Returned=$health.Returned;Failures=$health.Failures;ViewFailures=$health.ViewFailures;LogFailures=$health.LogFailures;LogUnavailable=$health.LogUnavailable;DebugOutcome='NotAttempted';RecoveryNoticeOutcome='NotAttempted';ConsoleReturned=$false;RecCallReturned=$false}
        $health.Events.Add($event);while($health.Events.Count -gt 8){$health.Events.RemoveAt(0);$health.Dropped++}
        if($transition -in @('failed','summary') -and $Receipt.LogOutcome -ne 'Queued'){
            # Original errors remain at the existing UI/error-log owner. If
            # that error log is unavailable, use bounded fixed console guidance
            # rather than recursively logging through it or copying its payload.
            try{Write-Host '[WARN][Operations] ECC bulk-action dispatch threw and its error could not be admitted to Program Log. The dequeued action may already have started; it is not replayed automatically. Review Operations before retrying.' -ForegroundColor Yellow;$event.ConsoleReturned=$true}catch{}
        }elseif($transition -eq 'returned_after_failure'){
            $event.RecoveryNoticeOutcome=Write-EccDiagnosticQueue $State.SharedState Operations 'ECC bulk-action dispatcher returned after an earlier dispatch failure. This confirms only the later callback returned; earlier actions, admission, execution and completion remain separate.' INFO
        }
        if(Test-EccHumanDebugEnabled $State.SharedState.Settings){
            $event.DebugOutcome=Write-EccDiagnosticQueue $State.SharedState Operations ('ECC called the bulk-action dispatcher on its Operations UI owner thread={0}, after dequeue; this observation is {1}. Dispatch returned={2}, original category={3}; error-notice call={4}, error-log admission={5}. Started UTC={6:o}, ended UTC={7:o}; dispatch={8:N2}ms, error-notice call={9:N2}ms, error-log call={10:N2}ms, total caller execution={11:N2}ms. Attempts={12}, returned={13}, throws={14}, notice failures={15}, log failures/unavailable={16}/{17}; owner={18}, revision={19}, older transitions evicted={20}. A throw can follow partial action effects; ECC does not replay this entry. Callback return does not prove admission, worker start/completion, game action, native paint or release. Batch interval/worker queue wait, layout and cleanup are not measured; observer publication follows this window.' -f $event.Thread,$transition,$event.DispatchReturned,$event.DispatchError,$event.ViewOutcome,$event.LogOutcome,$event.StartedUtc,$event.EndedUtc,$event.DispatchMs,$event.ViewNoticeMs,$event.ErrorLogMs,$event.ElapsedMs,$event.Attempts,$event.Returned,$event.Failures,$event.ViewFailures,$event.LogFailures,$event.LogUnavailable,$health.Id,$event.Revision,$health.Dropped) DEBUG
        }
    }catch{} # Publication cannot change/replay an already dequeued action.
    # Explicit REC follows its own gate even when human publication failed.
    try{if($event -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
        [Ecc.Diagnostics]::Note(('operation-batch-dispatch owner={0} revision={1} transition={2} returned={3} error={4} view={5} log={6} startedUtc={7:o} endedUtc={8:o} dispatchMs={9} viewMs={10} logMs={11} executionMs={12} thread={13} attempts={14} failures={15} evicted={16}' -f $health.Id,$event.Revision,$event.Transition,$event.DispatchReturned,$event.DispatchError,$event.ViewOutcome,$event.LogOutcome,$event.StartedUtc,$event.EndedUtc,$event.DispatchMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$event.ViewNoticeMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$event.ErrorLogMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$event.ElapsedMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$event.Thread,$event.Attempts,$event.Failures,$health.Dropped))
        $event.RecCallReturned=$true
    }}catch{}
}
function Invoke-EccOperationBatchDispatch {
    param([hashtable]$State,[hashtable]$Batch,[string]$Name,$Entry)
    # The timer already dequeued Entry. The dispatcher can have committed work
    # before throwing; preserve existing no-replay behavior and interval policy.
    # View/log failures are secondary reporting facts, not dispatch exceptions.
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $r=@{StartedUtc=[datetime]::UtcNow;EndedUtc=[datetime]::MinValue;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;DispatchReturned=$false;DispatchError='none';ViewOutcome='not_attempted';LogOutcome='NotAttempted';DispatchMs=0.0;ViewNoticeMs=0.0;ErrorLogMs=0.0;ElapsedMs=0.0}
    $failure=$null;$at=[Diagnostics.Stopwatch]::GetTimestamp()
    try{& $Batch.Dispatch $Entry|Out-Null;$r.DispatchReturned=$true}catch{$failure=$_}finally{$r.DispatchMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    if($failure){
        $r.DispatchError=_GetEccBatchDispatchFailureKind $failure
        $at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{$State.View.SetNotice("$Name could not dispatch an action: $($failure.Exception.Message)");$r.ViewOutcome='returned'}catch{$r.ViewOutcome='failed'}finally{$r.ViewNoticeMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $at=[Diagnostics.Stopwatch]::GetTimestamp()
        # Keep the existing original error at its existing Program Log owner;
        # new health/REC metadata never includes this message, name or entry.
        try{$r.LogOutcome=Write-EccDiagnosticQueue $State.SharedState Operations ("${Name}: $($failure.Exception.Message)") ERROR}catch{$r.LogOutcome='Failed'}finally{$r.ErrorLogMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    }
    $watch.Stop();$r.EndedUtc=[datetime]::UtcNow;$r.ElapsedMs=$watch.Elapsed.TotalMilliseconds
    _RecordEccOperationBatchDispatch $State $Batch $r
}
function Update-EccOperations {
    param([switch]$Final)
    if(-not $global:__EccOperationUiState -or (-not $Final -and -not $global:__EccOperationUiState.View)){return}
    $state=$global:__EccOperationUiState
    $cleanup=$state.SharedState.LogCleanupTransaction
    if($cleanup -and $cleanup.WorkDone -and $cleanup.UiCompletion -and [datetime]::UtcNow -ge $cleanup.NextUiAttempt){
        _UpdateCleanupUiCompletion $state.SharedState $cleanup
    }
    foreach($debugLine in $state.Manager.DrainDebugEvents(64)){
        if($state.Manager.DebugEnabled){
            try{if($null -ne $state.SharedState.LogQueue){$state.SharedState.LogQueue.Enqueue($debugLine);Set-EccDiagnosticPublication $state.SharedState Operations Queued}else{Set-EccDiagnosticPublication $state.SharedState Operations Unavailable}}
            catch{Set-EccDiagnosticPublication $state.SharedState Operations Failed}
        }
    }
    foreach($name in @($state.Batches.Keys)){
        $batch=$state.Batches[$name]
        if(-not $state.Manager.IsAccepting){$state.Batches.Remove($name);continue}
        if($batch.Entries.Count -and $state.Manager.CanAccept -and $state.Callbacks.Count -lt 64 -and (Get-Date) -ge $batch.NextAt){
            $entry=$batch.Entries.Dequeue()
            Invoke-EccOperationBatchDispatch $state $batch $name $entry
            $batch.NextAt=(Get-Date).AddMilliseconds($batch.IntervalMs)
        }
        if(-not $batch.Entries.Count){$state.Batches.Remove($name)}
    }
    $waiting=0;foreach($batch in $state.Batches.Values){$waiting+=$batch.Entries.Count}
    if($state.View){$state.View.BatchStatus=if($waiting){"$waiting bulk actions waiting"}else{''}}
    $records=@($state.Manager.GetSnapshots());$known=@{}
    foreach($record in $records){$known[$record.Id]=$true}
    foreach($id in @($state.Callbacks.Keys)){if(-not $known.ContainsKey($id)){$records+=$state.Callbacks[$id].Operation.Snapshot()}}
    foreach($record in $records) {
        if($record.State -eq 'Running'){
            $stage="$($record.State): $($record.Stage)"
            if($state.Stages[$record.Id] -ne $stage){
                $details=if($state.Manager.DebugEnabled){"; operation=$($record.Id)"}else{''}
                Write-EccOperationLog "$($record.Name): $stage$details" -DebugOnly:$record.DebugOnlyLog
                $state.Stages[$record.Id]=$stage
            }
        }
        if($state.Callbacks.ContainsKey($record.Id) -and $state.Callbacks[$record.Id].Owner -and $state.Callbacks[$record.Id].Owner.IsDisposed){[void]$state.Manager.Cancel($record.Id)}
        if($record.State -in @('Queued','Running') -or $state.Reported.ContainsKey($record.Id)){continue}
        $operation=$state.Manager.Find($record.Id)
        if(-not $operation -and $state.Callbacks.ContainsKey($record.Id)){$operation=$state.Callbacks[$record.Id].Operation}
        # Claim delivery before consuming the payload. A modal callback can
        # pump another tick while its final outcome is still undecided.
        $state.Reported[$record.Id]=$true
        $uiOutcome=$null
        $data=if($operation){$operation.TakeResult()}else{$null}
        if($state.Callbacks.ContainsKey($record.Id)){
            $callback=$state.Callbacks[$record.Id];$state.Callbacks.Remove($record.Id)
            # Consumed callbacks are never replayed after partial apply. Measure
            # this UI phase separately from the completed worker and queue wait.
            $uiStartedUtc=[datetime]::UtcNow;$uiClock=[Diagnostics.Stopwatch]::StartNew();$workerState=$record.State;$uiOutcome='owner_closed';$uiErrorType=$null
            try{
            if($state.View -and -not $state.View.IsDisposed -and (-not $callback.Owner -or -not $callback.Owner.IsDisposed)){
                $uiOutcome='no_apply_callback'
                try{if($callback.Action){$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-apply-start');& $callback.Action $record $data|Out-Null;$uiOutcome='callback_returned';$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-applied')}}
                catch{$uiOutcome='apply_failed';$uiErrorType=$_.Exception.GetType().FullName;$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-apply-failed');$operation.FailCompletion("Could not display the operation result: $($_.Exception.Message)");$record=$operation.Snapshot()}
            }elseif($callback.Discard){
                try{$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-discard-start');& $callback.Discard $record|Out-Null;$uiOutcome='discard_returned';$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-discarded')}
                catch{$uiOutcome='discard_failed';$uiErrorType=$_.Exception.GetType().FullName;$state.Manager.RecordUiDebugEvent($record.Id,'ui-result-discard-failed');$operation.FailCompletion("Could not clean up the discarded operation result: $($_.Exception.Message)");$record=$operation.Snapshot()}
            }
            }finally{
                $uiClock.Stop()
                # A failed observer cannot consume the remaining terminal report.
                try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::ManagedOperationUi($record.Id,$operation.DiagnosticParentId,$workerState,$uiOutcome,$uiClock.Elapsed.TotalMilliseconds,$uiErrorType,$uiStartedUtc)}}
                catch{$state.LastCompletionObserverFailureType=$_.Exception.GetBaseException().GetType().FullName}
                if($state.Manager.DebugEnabled){Write-EccOperationLog ("ECC finished the UI result callback on its owner thread; worker={0}, UI={1}, elapsedMs={2:n1}, operation={3}. Worker effects are retained; this does not confirm native paint or resource release." -f $workerState,$uiOutcome,$uiClock.Elapsed.TotalMilliseconds,$record.Id) DEBUG}
            }
        }
        $level=if($record.State -eq 'Failed'){'ERROR'}else{'INFO'}
        $parentSpan=if($operation){$operation.DiagnosticParentId}else{''}
        try{
            if('Ecc.Diagnostics' -as [type]){
                $pendingType=if($record.PipelineReleasePending){$record.PipelineCleanupErrorType}
                [Ecc.Diagnostics]::ManagedOperation($record.Id,$parentSpan,$record.State,$pendingType,$record.WorkerState,$record.QueueWaitMs,($record.ElapsedSeconds*1000.0))
            }
        }
        catch{$state.LastCompletionObserverFailureType=$_.Exception.GetBaseException().GetType().FullName}
        # The private completion error can contain file names or credentials.
        # Report the callback boundary without replaying an already consumed result.
        $notice=$record.Message
        if($record.CompletionError){
            $notice=if($uiOutcome -eq 'discard_failed'){'Cleanup failed after the view closed. Open Operations and check for pending cleanup before starting another operation.'}
                    else{'ECC could not finish displaying the result. Open Operations and check the affected item before repeating the action.'}
            $notice="Worker outcome: $($record.WorkerState). $notice"
        }
        $details=if($state.Manager.DebugEnabled){" in $([math]::Round($record.ElapsedSeconds,1))s. $notice operation=$($record.Id) parentSpan=$parentSpan"}else{". $notice"}
        Write-EccOperationLog "$($record.Name): $($record.State)$details" $level -DebugOnly:$record.DebugOnlyLog
        if($record.CompletionError -and $record.WorkerState -in @('Failed','Cancelled')){Write-EccOperationLog 'ECC also could not finish the result display or discarded-result cleanup. The original worker outcome is retained; resource release may need attention.' WARN}
        if($record.PipelineReleasePending){Write-EccOperationLog 'ECC retained an operation resource because pipeline cleanup is unconfirmed. Shutdown will retry release. The worker result is unchanged.' WARN}
        if($record.State -eq 'Failed' -and $state.View -and -not $state.View.IsDisposed){
            try{Show-EccOperations;$state.View.SelectOperation($record.Id);$state.View.SetNotice("$($record.Name) failed: $notice")}
            catch{$state.LastCompletionObserverFailureType=$_.Exception.GetBaseException().GetType().FullName}
        }
    }
    # Keep reporting bookkeeping bounded like the service history.
    $retained=@{};foreach($record in $state.Manager.GetSnapshots()){$retained[$record.Id]=$true}
    foreach($id in @($state.Reported.Keys)){if(-not $retained.ContainsKey($id)){$state.Reported.Remove($id)}}
    foreach($id in @($state.Stages.Keys)){if(-not $retained.ContainsKey($id)){$state.Stages.Remove($id)}}
}
function Start-EccOperationBatch {
    param([string]$Name,[object[]]$Entries,[scriptblock]$Dispatch,[int]$IntervalMs=250)
    $state=$global:__EccOperationUiState
    if(-not $state -or -not $state.Manager.IsAccepting){throw 'ECC is closing; bulk work cannot be started.'}
    if($state.Batches.ContainsKey($Name)){Show-EccOperations;$state.View.SetNotice("$Name is already dispatching its profiles.");return}
    if($state.Batches.Count -ge 4 -or $Entries.Count -gt 256){Show-EccOperations;$state.View.SetNotice('Too many bulk actions are waiting. Finish current work before requesting another batch.');return}
    $queue=[Collections.Generic.Queue[object]]::new();foreach($entry in $Entries){$queue.Enqueue($entry)}
    $state.Batches[$Name]=@{Entries=$queue;Dispatch=$Dispatch;IntervalMs=[math]::Max(1,$IntervalMs);NextAt=Get-Date}
    Show-EccOperations
    Update-EccOperations
}
function Suspend-EccOperationView {
    if($global:__EccOperationUiState){
        if($global:__EccOperationUiState.Timer){$global:__EccOperationUiState.Timer.Stop();$global:__EccOperationUiState.Timer.Dispose();$global:__EccOperationUiState.Timer=$null}
        if($global:__EccOperationUiState.View){$global:__EccOperationUiState.View.Dispose();$global:__EccOperationUiState.View=$null}
        $global:__EccOperationUiState.Reveal=$null
    }
}
function Stop-EccOperations {
    $state=$global:__EccOperationUiState
    if(-not $state){return}
    # Finish accepted work first. Dispose consumes any remaining payloads,
    # so the final apply/discard pass must run while those are still owned.
    $state.Manager.WaitForShutdown()
    Update-EccOperations -Final
    $state.Manager.Dispose()
    foreach($line in $state.Manager.DrainDebugEvents(512)){
        if($state.Manager.DebugEnabled -and $null -ne $state.SharedState.LogQueue){
            try{$state.SharedState.LogQueue.Enqueue($line)}
            catch{Set-EccDiagnosticPublication $state.SharedState Operations Failed}
        }
    }
    $state.Batches.Clear()
    Suspend-EccOperationView
}
Export-ModuleMember -Function Initialize-EccOperations,Connect-EccOperationView,Request-EccOperationCancel,Start-EccOperation,Start-EccOperationBatch,Show-EccOperations,Update-EccOperations,Suspend-EccOperationView,Stop-EccOperations

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.Operations' $script:eccImportClock $false}
