$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
function _PublishEccHytaleAuthNotice {
    param([hashtable]$SharedState,[string]$Prefix,[string]$Message,
        [ValidateSet('admission','delivery','refusal','worker')][string]$Phase)
    # A notice observes an action already decided by its owner. Never retry the
    # action, change authentication state or let a sink error replace its result.
    # An enqueue that throws may already have accepted the line: unconfirmed is
    # deliberately distinct from absent. Call return does not prove UI/disk delivery.
    $outcome='unavailable'
    try{
        if($null -ne $SharedState.LogQueue){
            $outcome='unconfirmed'
            [void]$SharedState.LogQueue.Enqueue('[HytaleAuth]['+$Prefix+'] '+$Message)
            $outcome='returned'
        }
    }catch{}
    try{
        $transition=$false
        # Four fixed phase slots, scalar receipts only; no auth code, URL, prefix,
        # message, raw exception, callback or sink is retained. No I/O under lock.
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if($null -eq $SharedState.HytaleAuthNoticeHealth){$SharedState.HytaleAuthNoticeHealth=@{}}
            $health=$SharedState.HytaleAuthNoticeHealth[$Phase]
            if($null -eq $health){$health=@{Observations=0L;returned=0L;unavailable=0L;unconfirmed=0L;LastOutcome='';LastUtc='';ThreadId=0};$SharedState.HytaleAuthNoticeHealth[$Phase]=$health}
            $transition=($health.LastOutcome -ne $outcome -and ($outcome -ne 'returned' -or $health.LastOutcome -ne ''))
            $health.Observations++;$health[$outcome]++;$health.LastOutcome=$outcome
            $health.LastUtc=[datetime]::UtcNow.ToString('o');$health.ThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        # REC owns its independent enablement. Broken evidence never recursively
        # uses the failed human sink; healthy notices add no performance chatter.
        if($transition -and ('Ecc.Diagnostics' -as [type])){[Ecc.Diagnostics]::Note('hytale-auth-notice phase='+$Phase+' outcome='+$outcome)}
    }catch{} # Missing/malformed health or REC leaves observation unavailable only.
}
function _NewEccHytaleDeviceTrace($SharedState){
    try{if($SharedState.EccOperations -and $SharedState.EccOperations.Manager){return $SharedState.EccOperations.Manager.CreateCommandTrace()}}catch{}
}
function Write-EccHytaleDeviceDebug {
    param([hashtable]$SharedState,[string]$Event,$Context=$null)
    try{if(-not $Context){$Context=_NewEccHytaleDeviceTrace $SharedState};if($Context){[void]$Context.TraceDecision($Event,1)}}catch{}
}
function Initialize-EccHytaleDeviceAuth {
    param([hashtable]$SharedState)
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{foreach($name in @('HytaleDevicePrompts','HytaleDeviceCapture','HytaleAuthRequests','HytaleAuthGenerations','HytaleReadiness')){if($null -eq $SharedState[$name]){$SharedState[$name]=[hashtable]::Synchronized(@{})}}}
    finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Get-EccHytaleDeviceSession {
    param([hashtable]$SharedState,[string]$Prefix)
    if(-not $SharedState.RunningServers){return ''}
    $run=$SharedState.RunningServers[$Prefix]
    if($run -and $run.Pid -and $run.StartTime){return ([string]$run.Pid+'|'+([datetime]$run.StartTime).ToUniversalTime().Ticks)}
    ''
}
function Test-EccHytaleDeviceUrl {
    param([string]$Url,[string]$Code='')
    if($Url -cnotmatch '\Ahttps://(?:oauth\.accounts\.hytale\.com/oauth2/device/verify|accounts\.hytale\.com/device)(?:\?user_code=([A-Za-z0-9-]{4,32}))?\z'){return $false}
    if($Matches[1] -and $Code -and $Matches[1] -cne $Code){return $false}
    return $true
}
function _TestEccHytaleAuthSource($SharedState,$Record){
    if(-not $Record -or $Record.Session -ne (Get-EccHytaleDeviceSession $SharedState $Record.Prefix)){return $false}
    if($Record.SourceIdentity -ne [string]$SharedState.GameLogSources[$Record.Prefix].Identity){return $false}
    if([string]$Record.AuthGeneration -ne [string]$SharedState.HytaleAuthGenerations[$Record.Prefix]){return $false}
    return $true
}
function Test-EccHytaleJoinable {
    param([hashtable]$SharedState,[string]$Prefix)
    if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.Profiles[$Prefix].KnownGame -ne 'Hytale'){return $false}
    $record=$null;if($SharedState.HytaleReadiness){$record=$SharedState.HytaleReadiness[$Prefix]}
    return [bool]($record -and (_TestEccHytaleAuthSource $SharedState $record) -and $record.Booted -and $record.Authenticated -and
        (Get-EccHytaleServerLoginSummary $SharedState $Prefix).State -eq 'Succeeded')
}
function _UpdateEccHytaleReadiness($SharedState,$Entry,[datetime]$Now){
    # Called only after the common session/source/replay/logger checks.
    $prefix=[string]$Entry.Prefix;$line=[string]$Entry.Line
    $prior=$SharedState.HytaleReadiness[$prefix]
    $next=if(_TestEccHytaleAuthSource $SharedState $prior){$prior.Clone()}else{@{Prefix=$prefix;Session=$Entry.Session;SourceIdentity=$Entry.SourceIdentity;AuthGeneration=$Entry.AuthGeneration;Booted=$false;Authenticated=$false;ReadyQueued=$false}}
    if($line -match '(?:^|\]\s*)Hytale Server Booted!(?:\s|$)'){
        if($line.Contains(']') -and $line -notmatch '^(?:\[[^\]\r\n]+\]\s*)?\[HytaleServer\]\s+'){return}
        $next.Booted=$true
    }elseif($line -match '(?:^|\]\s*)Authentication successful! Mode: (?:OAUTH_DEVICE|OAUTH_BROWSER|OAUTH_STORE|EXTERNAL_SESSION)\s*$'){
        # Saved credentials may authenticate without a preceding device flow.
        # Such unsolicited proof must be an actual ServerAuthManager record.
        if($line -notmatch '^(?:\[[^\]\r\n]+\]\s*)?\[ServerAuthManager\]\s+'){
            if($line.Contains(']')){return}
            $request=$SharedState.HytaleAuthRequests[$prefix];$capture=$SharedState.HytaleDeviceCapture[$prefix]
            if(-not (_TestEccHytaleAuthSource $SharedState $request) -and -not (_TestEccHytaleAuthSource $SharedState $capture)){return}
        }
        $next.Authenticated=$true
    }elseif($line -match '(?:^|\]\s*)(?:No server tokens configured\.\s+Use /auth login to authenticate\.|(?:Please\s+)?[Uu]se /auth login(?: device)? to authenticate\.|DEVICE AUTHORIZATION|Authentication (?:failed|cancelled|canceled)[.!]?)\s*$'){
        if($line -match 'No server tokens configured|[Uu]se /auth login' -and $line.Contains(']') -and $line -notmatch '^(?:\[[^\]\r\n]+\]\s*)?\[HytaleServer\]\s+'){return}
        $next.Authenticated=$false;$next.ReadyQueued=$false
    }else{return}
    $next.ObservedUtc=$Now;$SharedState.HytaleReadiness[$prefix]=$next
    if($next.Booted -and $next.Authenticated -and -not $next.ReadyQueued){
        $admit=Get-Command Add-EccUiGameEvent -ErrorAction SilentlyContinue
        if($admit -and (& $admit -SharedState $SharedState -Prefix $prefix -Kind Ready -SourcePath ([string]$Entry.Path))){$next=$next.Clone();$next.ReadyQueued=$true;$SharedState.HytaleReadiness[$prefix]=$next}
    }
}
function _GetEccHytaleAutomaticFailureType($Failure){
    $cause=$Failure.Exception.GetBaseException()
    if($cause -is [OperationCanceledException]){return 'cancelled'}
    if($cause -is [ObjectDisposedException]){return 'disposed'}
    if($cause -is [InvalidOperationException]){return 'invalid_operation'}
    return 'other'
}
function _SetEccHytaleAutomaticOutcome {
    param($SharedState,[string]$Prefix,[string]$RequestId,
        [ValidateSet('admission','initialization','validation','send')][string]$Phase,
        [ValidateSet('observing','queued','refused','superseded','cancelled','failed','returned','unconfirmed')][string]$Outcome,
        [ValidateSet('none','cancelled','disposed','invalid_operation','other','unavailable','refused')][string]$FailureType='none',
        [bool]$CommandAttempted=$false)
    $health=@{Phase=$Phase;Outcome=$Outcome;FailureType=$FailureType;CommandAttempted=$CommandAttempted;Authentication='not_assessed';ObservedUtc=[datetime]::UtcNow;RequestCurrent=$false}
    try{
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            $current=$SharedState.HytaleAuthRequests[$Prefix]
            if($current -and $current.Id -eq $RequestId){
                $health.RequestCurrent=$true;$next=$current.Clone();$next.OutcomeHealth=$health
                $SharedState.HytaleAuthRequests[$Prefix]=$next
            }
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    }catch{}
    try{
        if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
            [Ecc.Diagnostics]::Note('hytale-auto-phase-'+$Phase+'-outcome-'+$Outcome)
            if($FailureType -ne 'none'){[Ecc.Diagnostics]::Note('hytale-auto-failure-'+$FailureType)}
        }
    }catch{}
    return $health
}
function Invoke-EccHytaleAutomaticLogin {
    param([hashtable]$SharedState,[string]$Prefix,[string]$RequestId,$Operation)
    $request=$SharedState.HytaleAuthRequests[$Prefix]
    if($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.Profiles[$Prefix].KnownGame -ne 'Hytale' -or -not $request -or $request.Id -ne $RequestId -or $request.State -ne 'Queued' -or -not (_TestEccHytaleAuthSource $SharedState $request)){
        $health=_SetEccHytaleAutomaticOutcome $SharedState $Prefix $RequestId validation superseded
        return @{Success=$false;Message='Automatic Hytale login was superseded; no command sent.';OutcomeHealth=$health}
    }
    $next=$request.Clone();$next.State='Delivering';$SharedState.HytaleAuthRequests[$Prefix]=$next
    $success=$false;$phase='validation';$failureType='none';$outcome='unconfirmed';$attempted=$false
    try{
        if($Operation){$Operation.ThrowIfCancellationRequested()}
        if((-not $SharedState.DesktopTrackLaunch -and -not (Get-ServerStatus -Prefix $Prefix).Running) -or -not (_TestEccHytaleAuthSource $SharedState $request)){throw 'Current Hytale server unavailable.'}
        $phase='send';$attempted=$true
        if($SharedState.DesktopTrackLaunch){
            $sent=& $SharedState.DesktopAuthSend $Prefix '/auth login device'
            $success=$sent.outcome -eq 'adapter_returned'
        }else{
            $sent=Invoke-ServerCommandText -Prefix $Prefix -Command '/auth login device' -SharedState $SharedState -OperationContext $Operation
            $success=[bool]$sent.Success
        }
        $outcome=if($success){'returned'}else{'unconfirmed'}
    }catch{$success=$false;$failureType=_GetEccHytaleAutomaticFailureType $_;$outcome=if($failureType -eq 'cancelled'){'cancelled'}else{'failed'}}
    $current=$SharedState.HytaleAuthRequests[$Prefix]
    if($current -and $current.Id -eq $RequestId -and $current.State -eq 'Delivering'){
        $next=$current.Clone();$next.State=if($success){'WaitingForCode'}elseif($outcome -eq 'cancelled'){'Cancelled'}else{'Failed'};$SharedState.HytaleAuthRequests[$Prefix]=$next
    }
    $health=_SetEccHytaleAutomaticOutcome $SharedState $Prefix $RequestId $phase $outcome $failureType $attempted
    $message=if($success){'Device login requested. Waiting for the server-generated link and code.'}elseif($outcome -eq 'cancelled'){'Automatic device login was cancelled. Use Server Device Login in Hytale Manager to retry.'}else{'Device login command delivery was not confirmed. Use Server Device Login in Hytale Manager to retry.'}
    _PublishEccHytaleAuthNotice $SharedState $Prefix $message delivery
    Write-EccHytaleDeviceDebug $SharedState $(if($success){'device-auto-delivered'}elseif($outcome -eq 'cancelled'){'device-auto-cancelled'}else{'device-auto-failed'}) $request.DebugContext
    @{Success=$success;Message=$message;OutcomeHealth=$health}
}
function _RequestEccHytaleDeviceLogin($SharedState,$Entry,[datetime]$Now){
    $prefix=[string]$Entry.Prefix;$prior=$SharedState.HytaleAuthRequests[$prefix]
    # One automatic attempt per process session, including admission/delivery failure.
    if($prior -and $prior.Session -eq $Entry.Session){return}
    if($SharedState.DesktopTrackLaunch){
        $ready=$SharedState.HytaleReadiness[$prefix]
        if(-not (_TestEccHytaleAuthSource $SharedState $ready) -or -not $ready.Booted -or
           $Entry.Line -notmatch '^(?:\[[^\]\r\n]+\]\s*)?\[HytaleServer\]\s+'){return}
    }
    $prompt=$SharedState.HytaleDevicePrompts[$prefix];$capture=$SharedState.HytaleDeviceCapture[$prefix]
    $observing=((_TestEccHytaleAuthSource $SharedState $prompt) -and $prompt.State -eq 'Pending') -or ((_TestEccHytaleAuthSource $SharedState $capture) -and -not $capture.Invalid -and ($Now-$capture.StartedUtc).TotalSeconds -le 30)
    $record=@{Prefix=$prefix;Session=$Entry.Session;SourceIdentity=$Entry.SourceIdentity;AuthGeneration=$Entry.AuthGeneration;Id=[guid]::NewGuid().ToString('N');State=$(if($observing){'Observing'}else{'Queued'});RequiredUtc=$Now;DebugContext=(_NewEccHytaleDeviceTrace $SharedState)}
    $SharedState.HytaleAuthRequests[$prefix]=$record
    Write-EccHytaleDeviceDebug $SharedState 'device-auth-required' $record.DebugContext
    if($observing){$null=_SetEccHytaleAutomaticOutcome $SharedState $prefix $record.Id admission observing;return}
    # Desktop owns command delivery in the serialized server bridge, without
    # the Classic UI operation pool. Recheck session and status before sending.
    if($SharedState.DesktopTrackLaunch){
        $null=Invoke-EccHytaleAutomaticLogin -SharedState $SharedState -Prefix $prefix -RequestId $record.Id
        return
    }
    $admissionFailure='other'
    try{
        if(-not $SharedState.EccOperations.Manager){$admissionFailure='unavailable';throw 'Operations unavailable.'}
        $worker={param($Operation,$Arguments)
            try{
                Import-Module (Join-Path $Arguments.ModulesDir 'ServerManager.psm1') -ErrorAction Stop
                Initialize-ServerManager -SharedState $Arguments.SharedState
                Import-Module (Join-Path $Arguments.ModulesDir 'HytaleDeviceAuth.psm1') -ErrorAction Stop
                Invoke-EccHytaleAutomaticLogin -SharedState $Arguments.SharedState -Prefix $Arguments.Prefix -RequestId $Arguments.RequestId -Operation $Operation
            }catch{
                $cause=$_.Exception.GetBaseException()
                $category=if($cause -is [OperationCanceledException]){'cancelled'}elseif($cause -is [ObjectDisposedException]){'disposed'}elseif($cause -is [InvalidOperationException]){'invalid_operation'}else{'other'}
                $health=@{Phase='initialization';Outcome=$(if($category -eq 'cancelled'){'cancelled'}else{'failed'});FailureType=$category;CommandAttempted=$false;Authentication='not_assessed';ObservedUtc=[datetime]::UtcNow;RequestCurrent=$false}
                $current=$Arguments.SharedState.HytaleAuthRequests[$Arguments.Prefix]
                if($current -and $current.Id -eq $Arguments.RequestId -and $current.State -in @('Queued','Delivering')){$health.RequestCurrent=$true;$failed=$current.Clone();$failed.State=if($category -eq 'cancelled'){'Cancelled'}else{'Failed'};$failed.OutcomeHealth=$health;$Arguments.SharedState.HytaleAuthRequests[$Arguments.Prefix]=$failed}
                try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::Note('hytale-auto-initialization-'+$health.Outcome+'-'+$category)}}catch{}
                $message=if($category -eq 'cancelled'){'Device login worker was cancelled. Use Server Device Login in Hytale Manager to retry.'}else{'Device login worker failed. Use Server Device Login in Hytale Manager to retry.'}
                # Import may itself have failed before the notice helper exists.
                # Preserve the worker result even when either reporting route fails.
                try{
                    $auth=Get-Module HytaleDeviceAuth
                    if($auth){& $auth {param($state,$prefix,$text) _PublishEccHytaleAuthNotice $state $prefix $text worker} $Arguments.SharedState $Arguments.Prefix $message}
                    elseif($Arguments.SharedState.LogQueue){[void]$Arguments.SharedState.LogQueue.Enqueue('[HytaleAuth]['+$Arguments.Prefix+'] '+$message)}
                }catch{}
                @{Success=$false;Message=$message;OutcomeHealth=$health}
            }
        }
        $job=$SharedState.EccOperations.Manager.Submit('Hytale automatic device login','server:'+$prefix.ToUpperInvariant(),$worker.ToString(),@{ModulesDir=$PSScriptRoot;SharedState=$SharedState;Prefix=$prefix;RequestId=$record.Id},$false,'')
        if(-not $job.Accepted){$admissionFailure='refused';throw 'Admission refused.'}
        $null=_SetEccHytaleAutomaticOutcome $SharedState $prefix $record.Id admission queued
        _PublishEccHytaleAuthNotice $SharedState $prefix 'Server requested authentication. Queued one device login command.' admission
    }catch{
        if($admissionFailure -eq 'other'){$admissionFailure=_GetEccHytaleAutomaticFailureType $_}
        $current=$SharedState.HytaleAuthRequests[$prefix]
        if($current -and $current.Id -eq $record.Id){$next=$current.Clone();$next.State=if($admissionFailure -eq 'cancelled'){'Cancelled'}else{'Failed'};$SharedState.HytaleAuthRequests[$prefix]=$next}
        $null=_SetEccHytaleAutomaticOutcome $SharedState $prefix $record.Id admission $(if($admissionFailure -eq 'cancelled'){'cancelled'}else{'refused'}) $admissionFailure
        _PublishEccHytaleAuthNotice $SharedState $prefix 'Automatic login could not be queued. Use Server Device Login in Hytale Manager to retry.' refusal
        Write-EccHytaleDeviceDebug $SharedState 'device-auto-admission-failed' $record.DebugContext
    }
}
function Update-EccHytaleDeviceAuth {
    param([hashtable]$SharedState,$Entry,[datetime]$Now=[datetime]::UtcNow,[hashtable]$Observation)
    $prefix=[string]$Entry.Prefix;$profile=$SharedState.Profiles[$prefix]
    if(-not $profile -or $profile.KnownGame -ne 'Hytale' -or $SharedState.AppClosing){return}
    if(-not $Entry.Session -or $Entry.Session -ne (Get-EccHytaleDeviceSession $SharedState $prefix)){
        if([string]$Entry.Line -match '(?:^|\]\s*)DEVICE AUTHORIZATION\s*$'){Write-EccHytaleDeviceDebug $SharedState 'device-capture-stale-session'}
        return
    }
    Initialize-EccHytaleDeviceAuth $SharedState
    $record=@{Prefix=$prefix;Session=$Entry.Session;SourceIdentity=$Entry.SourceIdentity;AuthGeneration=$Entry.AuthGeneration}
    if(-not (_TestEccHytaleAuthSource $SharedState $record) -or $Entry.IsHistory -or $Entry.AuthLive -ceq $false){return}
    $line=[string]$Entry.Line;$old=$SharedState.HytaleDevicePrompts[$prefix]
    # Only accept a short, complete console response for a pending device session.
    # Connection Auth alone is a server setting and cannot prove a signed-in session.
    if($SharedState.DesktopTrackLaunch -and $Entry.AuthLive -eq $true -and $old -and
       $old.State -eq 'Pending' -and (!$old.ExpiresUtc -or $Now -lt $old.ExpiresUtc) -and
       (_TestEccHytaleAuthSource $SharedState $old)){
        if($line -match '^\[\d{4}/\d\d/\d\d [^\]]+\]\s+\[CommandManager\]\s+Console executed command: /?auth status\s*$'){
            $old.StatusProbe=@{Until=$Now.AddSeconds(4);Remaining=12}
            return
        }
        $probe=$old.StatusProbe
        if($probe -and $Now -lt $probe.Until -and $probe.Remaining -gt 0){
            $probe.Remaining--
            $field=$line -replace '^(?:\[\d{4}/\d\d/\d\d [^\]]+\]\s+)?\[AbstractCommand\]\s+',''
            if($field -match '^\s*Token Source:\s*(OAUTH_DEVICE|OAUTH_BROWSER|OAUTH_STORE|EXTERNAL_SESSION)\s*$'){$probe.Mode=$Matches[1]}
            elseif($field -match '^\s*Session Token:\s*(?:Present|Valid)\s*$'){$probe.Session=$true}
            elseif($field -match '^\s*Identity Token:\s*(?:Present|Valid)\s*$'){$probe.Identity=$true}
            elseif($field -match '^\s*(?:Token Source|Session Token|Identity Token):'){$old.Remove('StatusProbe');return}
            if($probe.Mode -and $probe.Session -and $probe.Identity){
                $ready=$SharedState.HytaleReadiness[$prefix]
                if($ready -and $ready.Booted -and (_TestEccHytaleAuthSource $SharedState $ready)){
                    $ready=$ready.Clone();$ready.Authenticated=$true;$ready.ObservedUtc=$Now
                    $SharedState.HytaleReadiness[$prefix]=$ready
                    $old.Remove('StatusProbe');$old.State='Ended';$old.Outcome='Succeeded';$old.EndedUtc=$Now
                    $SharedState.HytaleDeviceCapture.Remove($prefix)
                    $auto=$SharedState.HytaleAuthRequests[$prefix]
                    if($auto -and (_TestEccHytaleAuthSource $SharedState $auto)){$auto.State='Succeeded'}
                    Write-EccHytaleDeviceDebug $SharedState 'device-status-confirmed' $old.DebugContext
                    return
                }
            }
        }
    }
    # Control messages come from Hytale's auth/server loggers, never player chat.
    if($line.Contains(']') -and $line -notmatch '^(?:\[\d{4}[-/]\d{2}[-/]\d{2}[ T][^\]\r\n]*\]\s*)?\[(?:HytaleServer|AbstractCommand|ServerAuthManager)\]\s+'){return}
    # An early return for history, unrelated chat or an obsolete auth
    # generation cannot close an outstanding device-auth processing failure.
    if($Observation){$Observation.AuthAccepted=$true}
    if($Entry.AuthLive -eq $true){_UpdateEccHytaleReadiness $SharedState $Entry $Now}
    if($old -and -not (_TestEccHytaleAuthSource $SharedState $old)){$old=$null}
    if($line -match '(?:^|\]\s*)(?:No server tokens configured\.\s+Use /auth login to authenticate\.|(?:Please\s+)?[Uu]se /auth login(?: device)? to authenticate\.)\s*$'){
        if($line.Contains(']') -and $line -notmatch '^(?:\[[^\]\r\n]+\]\s*)?\[HytaleServer\]\s+'){return}
        if($Entry.AuthLive -eq $true){_RequestEccHytaleDeviceLogin $SharedState $Entry $Now};return
    }
    if($line -match '(?:^|\]\s*)DEVICE AUTHORIZATION\s*$'){
        $capture=$record.Clone();$capture.StartedUtc=$Now;$capture.Code='';$capture.Url='';$capture.Invalid=$false;$capture.DebugContext=_NewEccHytaleDeviceTrace $SharedState
        $SharedState.HytaleDeviceCapture[$prefix]=$capture
        $request=$SharedState.HytaleAuthRequests[$prefix]
        if($request -and (_TestEccHytaleAuthSource $SharedState $request)){$next=$request.Clone();$next.State='Observing';$SharedState.HytaleAuthRequests[$prefix]=$next}
        Write-EccHytaleDeviceDebug $SharedState 'device-capture-start' $capture.DebugContext;return
    }
    # Boot is not an authentication outcome and must not retire a live code.
    if($line -match '(?:^|\]\s*)(Authentication successful! Mode: [A-Z_]+|Authentication (?:failed|cancelled|canceled)[.!]?)\s*$'){
        $request=$SharedState.HytaleAuthRequests[$prefix]
        $capture=$SharedState.HytaleDeviceCapture[$prefix]
        if(-not $old -and -not (_TestEccHytaleAuthSource $SharedState $request) -and -not (_TestEccHytaleAuthSource $SharedState $capture)){return}
        $outcome=if($line -match 'Authentication successful!'){'Succeeded'}elseif($line -match 'Authentication failed'){'Failed'}else{'Cancelled'}
        if($old -and $old.State -eq 'Pending'){$next=$old.Clone();$next.EndedUtc=$Now;$next.State='Ended';$next.Outcome=$outcome;$SharedState.HytaleDevicePrompts[$prefix]=$next;Write-EccHytaleDeviceDebug $SharedState ('device-outcome-'+$outcome.ToLowerInvariant()) $old.DebugContext}
        $request=$SharedState.HytaleAuthRequests[$prefix]
        if($request -and (_TestEccHytaleAuthSource $SharedState $request)){$next=$request.Clone();$next.State=$outcome;$SharedState.HytaleAuthRequests[$prefix]=$next}
        $SharedState.HytaleDeviceCapture.Remove($prefix);return
    }
    $capture=$SharedState.HytaleDeviceCapture[$prefix]
    if(-not $capture -or -not (_TestEccHytaleAuthSource $SharedState $capture) -or $capture.Invalid -or ($Now-$capture.StartedUtc).TotalSeconds -gt 30){return}
    $next=$capture.Clone();$conflict=$false
    if($line -match '(?:^|\]\s*)(?:Visit:|Or visit:)\s+(\S+)\s*$'){
        $received=$Matches[1]
        if(-not (Test-EccHytaleDeviceUrl $received $next.Code)){$conflict=$true}
        else{$next.Url=$received;if($received -cmatch '\?user_code=([A-Za-z0-9-]{4,32})\z'){$next.Code=$Matches[1]}}
    }elseif($line -match '(?:^|\]\s*)Enter code:\s+([A-Za-z0-9-]{4,32})\s*$'){
        $code=$Matches[1];if(($next.Code -and $next.Code -cne $code) -or ($next.Url -and -not (Test-EccHytaleDeviceUrl $next.Url $code))){$conflict=$true}else{$next.Code=$code}
    }elseif($line -match '(?:^|\]\s*)Waiting for authorization \(expires in ([0-9]{1,5}) seconds\)\.\.\.\s*$'){
        $seconds=[int]$Matches[1]
        if($old -and $old.State -eq 'Pending' -and $next.Code -ceq $old.Code -and $seconds -ge 0){
            $deadline=$old.StartedUtc.AddSeconds($seconds)
            if(-not $old.ExpiresUtc -or $deadline -lt $old.ExpiresUtc){$updated=$old.Clone();$updated.ExpiresUtc=$deadline;$SharedState.HytaleDevicePrompts[$prefix]=$updated;Write-EccHytaleDeviceDebug $SharedState 'device-deadline-shortened' $old.DebugContext}
        };return
    }else{return}
    if($conflict){
        $next.Invalid=$true;$SharedState.HytaleDeviceCapture[$prefix]=$next
        if($old -and $old.State -eq 'Pending' -and $old.StartedUtc -eq $capture.StartedUtc){$ended=$old.Clone();$ended.State='Ended';$ended.Outcome='Failed';$ended.EndedUtc=$Now;$SharedState.HytaleDevicePrompts[$prefix]=$ended}
        Write-EccHytaleDeviceDebug $SharedState 'device-capture-code-conflict' $next.DebugContext;return
    }
    $SharedState.HytaleDeviceCapture[$prefix]=$next
    if(-not $next.Code -or -not $next.Url){return}
    if($old -and $old.Code -ceq $next.Code){if($old.State -eq 'Pending' -and $old.Url -cne $next.Url -and ($next.Url.Contains('?') -or -not $old.Url.Contains('?'))){$updated=$old.Clone();$updated.Url=$next.Url;$SharedState.HytaleDevicePrompts[$prefix]=$updated};return}
    $prior=0
    if($old){$end=$Now;if($old.EndedUtc -and $old.EndedUtc -lt $end){$end=$old.EndedUtc};if($old.ExpiresUtc -and $old.ExpiresUtc -lt $end){$end=$old.ExpiresUtc};$prior=[Math]::Min(900,[double]$old.PriorWaitSeconds+[Math]::Max(0,($end-$old.StartedUtc).TotalSeconds))}
    $prompt=$record.Clone();$prompt.Code=$next.Code;$prompt.Url=$next.Url;$prompt.StartedUtc=$next.StartedUtc;$prompt.PriorWaitSeconds=$prior;$prompt.ExpiresUtc=$null;$prompt.EndedUtc=$null;$prompt.State='Pending';$prompt.Id=[guid]::NewGuid().ToString('N');$prompt.DebugContext=$next.DebugContext
    $SharedState.HytaleDevicePrompts[$prefix]=$prompt
    Write-EccHytaleDeviceDebug $SharedState 'device-prompt-published' $next.DebugContext
}
function Get-EccHytaleDevicePrompt {
    param([hashtable]$SharedState,[string]$Prefix,[datetime]$Now=[datetime]::UtcNow)
    if($null -eq $SharedState.HytaleDevicePrompts){return $null}
    $prompt=$SharedState.HytaleDevicePrompts[$Prefix]
    if(-not $prompt -or $prompt.Code -cnotmatch '\A[A-Za-z0-9-]{4,32}\z' -or -not (Test-EccHytaleDeviceUrl $prompt.Url $prompt.Code)){return $null}
    if($SharedState.AppClosing -or $prompt.State -ne 'Pending' -or ($prompt.ExpiresUtc -and $prompt.ExpiresUtc -le $Now) -or -not (_TestEccHytaleAuthSource $SharedState $prompt) -or $SharedState.Profiles[$Prefix].KnownGame -ne 'Hytale'){return $null}
    $prompt
}
function Get-EccHytaleDeviceWaitSeconds {
    param([hashtable]$SharedState,[string]$Prefix,[datetime]$Now=[datetime]::UtcNow)
    if($null -eq $SharedState.HytaleDevicePrompts){return 0}
    $prompt=$SharedState.HytaleDevicePrompts[$Prefix]
    if(-not (_TestEccHytaleAuthSource $SharedState $prompt) -or $SharedState.Profiles[$Prefix].KnownGame -ne 'Hytale'){return 0}
    $end=$Now;if($prompt.EndedUtc -and $prompt.EndedUtc -lt $end){$end=$prompt.EndedUtc};if($prompt.ExpiresUtc -and $prompt.ExpiresUtc -lt $end){$end=$prompt.ExpiresUtc}
    # Bounded startup grace, not a claim about the server's code/token expiry.
    [Math]::Max(0,[Math]::Min(900,[double]$prompt.PriorWaitSeconds+($end-$prompt.StartedUtc).TotalSeconds))
}
function Get-EccHytaleServerLoginSummary {
    param([hashtable]$SharedState,[string]$Prefix,[datetime]$Now=[datetime]::UtcNow)
    $state='Unknown';$text='No server login result observed. Use Server Auth Status and check the profile log.';$deadline=$null;$observed=$null
    $profile=$null;if($SharedState.Profiles){$profile=$SharedState.Profiles[$Prefix]};$session=Get-EccHytaleDeviceSession $SharedState $Prefix
    if($SharedState.AppClosing -or -not $profile -or $profile.KnownGame -ne 'Hytale'){$state='Unavailable';$text='Server login status is unavailable.'}
    elseif(-not $session){$state='Stopped';$text='Server is stopped. Start it before requesting server login.'}
    else{
        $prompt=$null;if($SharedState.HytaleDevicePrompts){$prompt=$SharedState.HytaleDevicePrompts[$Prefix]}
        $request=$null;if($SharedState.HytaleAuthRequests){$request=$SharedState.HytaleAuthRequests[$Prefix]}
        if(_TestEccHytaleAuthSource $SharedState $prompt){
            if($prompt.State -eq 'Pending'){
                $deadline=$prompt.ExpiresUtc
                if($deadline -and $deadline -le $Now){$state='Expired';$text='Device code expired. Request Server Device Login again.'}
                else{$state='Pending';$text='Waiting for browser approval. '+$(if($deadline){'Device code expires at '+$deadline.ToLocalTime().ToString('T')+'.'}else{'Server has not reported code expiry.'})+' Use Show Server Login Prompt.'}
            }else{
                $observed=$prompt.EndedUtc;$state=[string]$prompt.Outcome
                $text=switch($state){Succeeded {'Last server login succeeded. Token expiry was not reported.'} Failed {'Last server login failed. Check the profile log, then retry Server Device Login.'} Cancelled {'Last server login was cancelled. Use Server Device Login to try again.'} default {$state='Unknown';'Authentication was not confirmed. Use Server Auth Status.'}}
            }
        }elseif(_TestEccHytaleAuthSource $SharedState $request){
            $state=$request.State
            $text=switch($state){Failed {'Server requires authentication. Automatic login could not be completed; use Server Device Login to retry.'} Succeeded {'Last server login succeeded. Token expiry was not reported.'} Cancelled {'Server login was cancelled. Use Server Device Login to retry.'} default {'Server requires authentication. Device login requested; waiting for its server-generated link/code. Use Server Device Login to retry if needed.'}}
        }elseif($SharedState.HytaleReadiness -and (_TestEccHytaleAuthSource $SharedState $SharedState.HytaleReadiness[$Prefix]) -and $SharedState.HytaleReadiness[$Prefix].Authenticated){
            $state='Succeeded';$text='Server authentication succeeded. Token expiry was not reported.';$observed=$SharedState.HytaleReadiness[$Prefix].ObservedUtc
        }
    }
    [pscustomobject]@{State=$state;Text=$text;DeviceExpiresUtc=$deadline;ObservedUtc=$observed;TokenExpiresUtc=$null}
}
Export-ModuleMember -Function Initialize-EccHytaleDeviceAuth,Update-EccHytaleDeviceAuth,Get-EccHytaleDevicePrompt,Get-EccHytaleDeviceWaitSeconds,Get-EccHytaleDeviceSession,Get-EccHytaleServerLoginSummary,Write-EccHytaleDeviceDebug,Test-EccHytaleDeviceUrl,Invoke-EccHytaleAutomaticLogin,Test-EccHytaleJoinable

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.HytaleDeviceAuth' $script:eccImportClock $false}
