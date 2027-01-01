$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Lightweight bootstrap/host owner: no Operations/WinForms import or background
# thread. Host transcript commands must stay in their owning thread/runspace.
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1)
function New-EccTranscriptCapture {
    return @{Id=[guid]::NewGuid().ToString('N');State='not_started';Ownership='none';Owned=$false;Uncertain=$false;ClearOutcome='not_requested';StartAttempts=0L;StopAttempts=0L;Revision=0L;Dropped=0L;FailureKey='';Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Runspace=[runspace]::DefaultRunspace.InstanceId;Events=[Collections.Generic.List[hashtable]]::new()}
}
function _TranscriptCaptureErrorKind($ErrorRecord){
    if(-not $ErrorRecord){return 'none'}
    $errorObject=$ErrorRecord.Exception.GetBaseException()
    if($errorObject -is [UnauthorizedAccessException]){return 'access_denied'}
    if($errorObject -is [IO.IOException]){return 'io'}
    if($errorObject -is [InvalidOperationException]){return 'invalid_operation'}
    return 'other'
}
function Publish-EccTranscriptCapture {
    param([hashtable]$Capture,[hashtable]$SharedState)
    if(-not $Capture){return}
    if($SharedState){$SharedState.ConsoleTranscriptCapture=$Capture}
    $closing=$SharedState -and ($SharedState.AppClosing -or $SharedState.GuiCleanupComplete -or $SharedState.ShutdownJournalDeferred)
    foreach($event in $Capture.Events){
        # Early failure goes to the host before any writer exists. Once bound,
        # admit the same bounded notice to Program Log once; admission is not
        # display/persistence. Never refill a sealed shutdown journal.
        if($event.Notice -and -not $event.QueuePublished -and $SharedState -and -not $closing){
            try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($event.Notice);$event.QueuePublished=$true}}catch{}
        }
        if($event.Notice -and -not $event.ConsolePublished -and (-not $event.QueuePublished)){
            try{Write-Host $event.Notice -ForegroundColor Yellow;$event.ConsolePublished=$true}catch{}
        }
        if($SharedState -and (Test-EccHumanDebugEnabled $SharedState.Settings) -and -not $event.DebugPublished){
            $work=switch($event.Action){clear{'reset the console transcript file'} start{'start host console capture'} pause{'pause console capture for file maintenance'} resume{'resume console capture after maintenance'} stop{'stop host console capture'}}
            $detail='[DEBUG][Transcript] ECC processed the request to {0}: outcome={1}, state={2}, ownership={3}, reason={4}, error category={5}. Host commands require the owning thread/runspace; caller thread={12}, owner thread={13}. Started UTC={6:o}, ended UTC={7:o}, elapsed={8:N2}ms; capture={9}, revision={10}, older history entries evicted={11}. These are host/file-call timings; complete output capture and durable journal delivery are not confirmed.' -f $work,$event.Outcome,$event.State,$event.Ownership,$event.Reason,$event.ErrorType,$event.StartedUtc,$event.EndedUtc,$event.ElapsedMs,$Capture.Id,$event.Revision,$Capture.Dropped,$event.Thread,$Capture.Thread
            try{
                if(-not $closing -and $null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($detail)}else{Write-Host $detail -ForegroundColor Gray}
                $event.DebugPublished=$true
            }catch{}
        }
        # Explicit REC is independent of preferences and the human sinks. Old
        # bootstrap chronology survives publication after the recorder starts.
        try{if(-not $event.Recorded -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
            [Ecc.Diagnostics]::TranscriptCapture($Capture.Id,$event.Revision,$event.Action,$event.Outcome,$event.State,$event.Ownership,$event.Reason,$event.ErrorType,$event.StartedUtc,$event.EndedUtc,$event.ElapsedMs,$event.Thread,$Capture.Dropped)
            $event.Recorded=$true
        }}catch{}
    }
}
function Set-EccTranscriptCaptureOutcome {
    param([hashtable]$Capture,[ValidateSet('clear','start','pause','resume','stop')][string]$Action,
        [ValidateSet('returned','failed','refused')][string]$Outcome,[datetime]$StartedUtc,[double]$ElapsedMs,
        [ValidateSet('none','clear_failed','start_failed','stop_failed','wrong_owner','unconfirmed_start','unconfirmed_stop','prior_unconfirmed')][string]$Reason='none',
        [ValidateSet('none','access_denied','io','invalid_operation','other')][string]$ErrorType='none',[hashtable]$SharedState)
    if(-not $Capture){return}
    try{
    $notice=''
    if($Action -eq 'clear'){
        $Capture.ClearOutcome=$Outcome
        if($Outcome -eq 'failed'){$Capture.State='not_started'}
    }elseif($Outcome -eq 'returned'){
        if($Action -in @('start','resume')){$Capture.Owned=$true;$Capture.State='active';$Capture.Ownership=if($Capture.Uncertain){'owned_uncertain'}else{'owned'}}
        elseif($Action -eq 'pause'){$Capture.Owned=$false;$Capture.State='paused';$Capture.Ownership=if($Capture.Uncertain){'uncertain'}else{'paused'}}
        else{$Capture.Owned=$false;$Capture.State=if($Capture.Uncertain){'stop_unconfirmed'}else{'stopped'};$Capture.Ownership=if($Capture.Uncertain){'uncertain'}else{'released'}}
    }elseif($Outcome -eq 'failed'){
        # A throwing host call can have partial effects. Keep uncertainty in the
        # health owner even when an older maintenance slot releases separately.
        $Capture.Uncertain=$true;$Capture.Ownership='uncertain'
        $Capture.State=if($Action -in @('start','resume')){'start_failed'}else{'stop_unconfirmed'}
    }
    if($Outcome -in @('failed','refused')){
        $key=$Action+'|'+$Reason
        if($Capture.FailureKey -ne $key){
            $Capture.FailureKey=$key
            $purpose=switch($Reason){clear_failed{'reset the console transcript file; capture was not started'} start_failed{'start console transcription; capture is unconfirmed'} stop_failed{'confirm that console transcription stopped; ownership remains uncertain'} wrong_owner{'run the transcript command outside its owning host thread/runspace'} default{'confirm transcript ownership; the host command was refused'}}
            $notice='[WARN][Transcript] ECC could not '+$purpose+'. Startup can continue; Program Log, its disk journal and REC are separate capture paths.'
        }
    }elseif($Action -in @('start','resume') -and $Capture.FailureKey -and -not $Capture.Uncertain){
        $notice='[INFO][Transcript] ECC console capture recovered: the host start command returned. Earlier output gaps and complete capture remain unverified.';$Capture.FailureKey=''
    }
    $Capture.Revision++
    $Capture.Events.Add(@{Revision=$Capture.Revision;Action=$Action;Outcome=$Outcome;State=$Capture.State;Ownership=$Capture.Ownership;Reason=$Reason;ErrorType=$ErrorType;StartedUtc=$StartedUtc;EndedUtc=[datetime]::UtcNow;ElapsedMs=[Math]::Max(0,$ElapsedMs);Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Notice=$notice;ConsolePublished=$false;QueuePublished=$false;DebugPublished=$false;Recorded=$false})
    while($Capture.Events.Count -gt 8){$Capture.Events.RemoveAt(0);$Capture.Dropped++}
    Publish-EccTranscriptCapture $Capture $SharedState
    }catch{} # A diagnostic adapter must never change a returned host call.
}
function _TestTranscriptCaptureOwner([hashtable]$Capture){
    return $Capture.Thread -eq [Threading.Thread]::CurrentThread.ManagedThreadId -and $Capture.Runspace -eq [runspace]::DefaultRunspace.InstanceId
}
function Start-EccTranscriptCapture {
    param([hashtable]$Capture,[string]$Path,[switch]$Clear,[switch]$Append,[hashtable]$SharedState)
    if($Capture.Owned -and $Capture.State -eq 'active'){return}
    $started=[datetime]::UtcNow;$watch=[Diagnostics.Stopwatch]::StartNew()
    if(-not (_TestTranscriptCaptureOwner $Capture)){
        Set-EccTranscriptCaptureOutcome $Capture start refused $started $watch.Elapsed.TotalMilliseconds wrong_owner -SharedState $SharedState;return
    }
    if($Capture.Uncertain){
        Set-EccTranscriptCaptureOutcome $Capture start refused $started $watch.Elapsed.TotalMilliseconds unconfirmed_start -SharedState $SharedState;return
    }
    try{Assert-EccPortableWrite $Path}
    catch{Set-EccTranscriptCaptureOutcome $Capture start refused $started $watch.Elapsed.TotalMilliseconds start_failed access_denied $SharedState;return}
    if($Clear){
        try{[IO.File]::WriteAllText($Path,'');Set-EccTranscriptCaptureOutcome $Capture clear returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState}
        catch{Set-EccTranscriptCaptureOutcome $Capture clear failed $started $watch.Elapsed.TotalMilliseconds clear_failed (_TranscriptCaptureErrorKind $_) $SharedState;return}
    }
    $started=[datetime]::UtcNow;$watch.Restart();$Capture.StartAttempts++
    try{
        if($Append){Start-Transcript -LiteralPath $Path -Append -ErrorAction Stop|Out-Null}else{Start-Transcript -LiteralPath $Path -Force -ErrorAction Stop|Out-Null}
        Set-EccTranscriptCaptureOutcome $Capture start returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState
    }catch{Set-EccTranscriptCaptureOutcome $Capture start failed $started $watch.Elapsed.TotalMilliseconds start_failed (_TranscriptCaptureErrorKind $_) $SharedState}
}
function Stop-EccTranscriptCapture {
    param([hashtable]$Capture,[hashtable]$SharedState)
    if(-not $Capture -or $Capture.State -in @('stopped','paused','stop_unconfirmed') -or ($Capture.State -eq 'not_started' -and -not $Capture.Uncertain)){return}
    $started=[datetime]::UtcNow;$watch=[Diagnostics.Stopwatch]::StartNew()
    if(-not (_TestTranscriptCaptureOwner $Capture)){
        Set-EccTranscriptCaptureOutcome $Capture stop refused $started $watch.Elapsed.TotalMilliseconds wrong_owner -SharedState $SharedState;return
    }
    # Do not stop an unrelated host transcript after our own start failed, or
    # replay an uncertain stop from the launcher's finally path.
    if(-not $Capture.Owned -or $Capture.State -eq 'stop_unconfirmed'){
        Set-EccTranscriptCaptureOutcome $Capture stop refused $started $watch.Elapsed.TotalMilliseconds unconfirmed_stop -SharedState $SharedState;return
    }
    $Capture.StopAttempts++
    try{Stop-Transcript -ErrorAction Stop|Out-Null;Set-EccTranscriptCaptureOutcome $Capture stop returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState}
    catch{Set-EccTranscriptCaptureOutcome $Capture stop failed $started $watch.Elapsed.TotalMilliseconds stop_failed (_TranscriptCaptureErrorKind $_) $SharedState}
}
Export-ModuleMember -Function New-EccTranscriptCapture,Start-EccTranscriptCapture,Stop-EccTranscriptCapture,Publish-EccTranscriptCapture,Set-EccTranscriptCaptureOutcome

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.TranscriptCapture' $script:eccImportClock $false}
