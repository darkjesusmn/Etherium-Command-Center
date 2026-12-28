$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# =============================================================================
# DiscordListener.psm1  -  Discord REST polling + webhook delivery
# =============================================================================

Import-Module (Join-Path $PSScriptRoot 'HttpResources.psm1') -ErrorAction Stop
$script:State      = $null
$script:ModuleRoot = $PSScriptRoot
$script:DefaultHttpTimeoutMs = 10000
 $script:MaxLoggedHttpBodyChars = 300

function Initialize-DiscordListener {
    param([hashtable]$SharedState)
    if(-not [object]::ReferenceEquals($script:State,$SharedState)){$script:QueueHealth=$null}
    $script:State = $SharedState
}

function _GetDiscordHttpTimeoutMs {
    if ($script:State -and $script:State.Settings -and $script:State.Settings.ContainsKey('DiscordHttpTimeoutMs')) {
        try {
            $value = [int]$script:State.Settings.DiscordHttpTimeoutMs
            if ($value -gt 0) { return $value }
        } catch { }
    }
    return $script:DefaultHttpTimeoutMs
}

function _TrimHttpLogBody {
    param([string]$Body)

    if (-not $Body) { return '' }
    $clean = ($Body -replace '\s+', ' ').Trim()
    if ($clean.Length -gt $script:MaxLoggedHttpBodyChars) {
        return $clean.Substring(0, $script:MaxLoggedHttpBodyChars) + '...'
    }
    return $clean
}

function _GetHttpErrorDetails {
    param([Parameter(Mandatory = $true)]$ErrorRecord)
    $owner=New-EccHttpResourceScope discord_api $script:State
    Set-EccHttpPrimary $owner $ErrorRecord
    try{
        $info=Get-EccHttpErrorInfo $owner $ErrorRecord -ReadBody
        return [ordered]@{StatusCode=$info.Status;StatusDescription='';Body=(_TrimHttpLogBody $info.Body);ErrorType=$info.Kind;IsTimeout=($info.Kind -eq 'timeout')}
    }finally{Complete-EccHttpResourceScope $owner}
}

# -----------------------------------------------------------------------------
#  Low-level HTTP helper
# -----------------------------------------------------------------------------
function _DiscordRequest {
    param(
        [string]$Path,
        [string]$Method = 'GET',
        [string]$Body   = '',
        [string]$Token  = '',
        [int]$TimeoutMs = 0,
        [hashtable]$PollOutcome,
        [switch]$AttachPatch,
        [hashtable[]]$Uploads
    )

    $url = "https://discord.com/api/v10$Path"
    $effectiveTimeoutMs = if ($TimeoutMs -gt 0) { $TimeoutMs } else { $script:DefaultHttpTimeoutMs }
    $startedAt = Get-Date
    $httpOwner=New-EccHttpResourceScope discord_api $script:State

    try {
        $req = [System.Net.HttpWebRequest]::Create($url)
        $req.Method      = $Method
        $req.AllowAutoRedirect = $false
        $req.ContentType = 'application/json'
        $req.UserAgent   = 'DiscordBot (Etherium Command Center, 1.0)'
        $req.Timeout = $effectiveTimeoutMs
        $req.ReadWriteTimeout = $effectiveTimeoutMs

        if ($Token) {
            $req.Headers['Authorization'] = "Bot $Token"
        }

        if ($Body -and $Method -ne 'GET') {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($Body)
            $req.ContentLength = $bytes.Length
            $files=@()
            if($AttachPatch){
                # Only the bundled mascot is read from disk. No message-supplied paths.
                $art=Get-Item -LiteralPath (Join-Path $PSScriptRoot '..\Config\Branding\patchy.png') -ErrorAction Stop
                if($art.Length -gt 8388608 -or $art.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Invalid Patch asset.'}
                $png=[IO.File]::ReadAllBytes($art.FullName)
                if($png.Length -lt 8 -or [BitConverter]::ToString($png,0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw 'Invalid Patch artwork.'}
                $files+=@{filename='patchy.png';bytes=$png}
            }
            if($Uploads){
                if($Uploads.Count+$files.Count -gt 2){throw 'Too many uploads.'}
                foreach($file in $Uploads){
                    if($file.filename -isnot [string] -or $file.filename -cnotmatch '\A(thumbnail|image)\.(png|jpg)\z' -or
                       $file.bytes -isnot [byte[]] -or $file.bytes.Length -lt 24 -or $file.bytes.Length -gt 2097152){throw 'Invalid upload.'}
                    $files+=$file
                }
            }
            if($files.Count){
                $boundary='ECC'+[guid]::NewGuid().ToString('N')
                $req.ContentType="multipart/form-data; boundary=$boundary"
                $crlf="`r`n"
                $head=[Text.Encoding]::UTF8.GetBytes("--$boundary"+$crlf+'Content-Disposition: form-data; name="payload_json"'+$crlf+'Content-Type: application/json'+$crlf+$crlf)
                $end=[Text.Encoding]::ASCII.GetBytes($crlf+"--$boundary--"+$crlf)
                $req.ContentLength=$head.Length+$bytes.Length+$end.Length
                for($i=0;$i -lt $files.Count;$i++){
                    $file=$files[$i]
                    $mime=if($file.filename.EndsWith('.png')){'image/png'}else{'image/jpeg'}
                    $field='Content-Disposition: form-data; name="files[{0}]"; filename="{1}"' -f $i,$file.filename
                    $file.header=[Text.Encoding]::ASCII.GetBytes($crlf+"--$boundary"+$crlf+$field+$crlf+"Content-Type: $mime"+$crlf+$crlf)
                    $req.ContentLength+=$file.header.Length+$file.bytes.Length
                }
            }
            $s = $req.GetRequestStream()
            Add-EccHttpResource $httpOwner requestStream $s
            if($files.Count){$s.Write($head,0,$head.Length)}
            $s.Write($bytes, 0, $bytes.Length)
            if($files.Count){
                foreach($file in $files){
                    $s.Write($file.header,0,$file.header.Length)
                    $s.Write($file.bytes,0,$file.bytes.Length)
                }
                $s.Write($end,0,$end.Length)
            }
            Close-EccHttpResource $httpOwner requestStream -ThrowOnFailure
        }

        $resp   = $req.GetResponse()
        Add-EccHttpResource $httpOwner response $resp
        $responseStream=$resp.GetResponseStream();Add-EccHttpResource $httpOwner responseStream $responseStream
        $reader = New-EccHttpResourceReader $httpOwner reader $responseStream
        $text   = $reader.ReadToEnd()
        $statusCode = ''
        $statusDesc = ''
        try { $statusCode = [int]$resp.StatusCode } catch { $statusCode = '' }
        try { $statusDesc = $resp.StatusDescription } catch { $statusDesc = '' }
        Close-EccHttpResource $httpOwner reader -ThrowOnFailure
        Close-EccHttpResource $httpOwner responseStream -ThrowOnFailure
        Close-EccHttpResource $httpOwner response -ThrowOnFailure
        $elapsedMs = [int][Math]::Round(((Get-Date) - $startedAt).TotalMilliseconds)
        if($null -ne $PollOutcome){$PollOutcome.outcome='returned';$PollOutcome.statusCode=if($statusCode -is [int]){$statusCode}else{$null}}
        else{_DLog "Discord API request returned; HTTP=$statusCode; elapsedMs=$elapsedMs." -Level DEBUG}
        return $text
    }
    catch {
        $err = $_
        Set-EccHttpPrimary $httpOwner $err
        $info=Get-EccHttpErrorInfo $httpOwner $err
        if($null -ne $PollOutcome){
            # Polling has its own bounded, payload-free episode observer. Do not
            # read error bodies or emit a request/URL/error line on every poll.
            $code=$info.Status
            $PollOutcome.statusCode=$code
            $PollOutcome.retryAfter=$info.RetryAfter
            $PollOutcome.outcome=if($info.Kind -eq 'timeout'){'timeout'}elseif($null -ne $code){'http_failure'}else{'transport_failure'}
            return $null
        }
        $elapsedMs = [int][Math]::Round(((Get-Date) - $startedAt).TotalMilliseconds)
        try{_DLog "Discord API request failed; category=$($info.Kind); HTTP=$($info.Status); elapsedMs=$elapsedMs." -Level ERROR}catch{}
        return $null
    }finally{Complete-EccHttpResourceScope $httpOwner}
}

# -----------------------------------------------------------------------------
#  Send a message as the bot to a channel
# -----------------------------------------------------------------------------
function _SendBotMessage {
    param(
        [string]$Token,
        [string]$ChannelId,
        [string]$Content,
        [int]$TimeoutMs = 0,
        [switch]$QueueDelivery
    )

    if (-not $Token -or -not $ChannelId -or -not $Content) { return $false }

    try {
        if(-not $QueueDelivery){_DLog "Sending bot message -> channel=$ChannelId len=$($Content.Length)" -Level DEBUG}
        $body = @{ content = $Content } | ConvertTo-Json -Compress
        $requestArgs=@{Path="/channels/$ChannelId/messages";Method='POST';Body=$body;Token=$Token;TimeoutMs=$TimeoutMs}
        if($QueueDelivery){$requestArgs.PollOutcome=@{}}
        $resp = _DiscordRequest @requestArgs
        return ($null -ne $resp)
    } catch {
        if(-not $QueueDelivery){_DLog "Bot message send failed: $_" -Level WARN}
        return $false
    }
}

# -----------------------------------------------------------------------------
#  Logging helper
# -----------------------------------------------------------------------------
function _DLog {
    param([string]$Msg, [string]$Level = 'INFO')

    if ($Level -eq 'DEBUG') {
        $dbg = $false
        if ($script:State -and $script:State.Settings) {
            $dbg = if($script:State.Settings.ContainsKey('DebugMode')){$script:State.Settings.DebugMode -eq $true}else{$script:State.Settings.EnableDebugLogging -eq $true}
        }
        if (-not $dbg) { return }
    }

    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $entry = "[$ts][$Level][Discord] $Msg"

    if ($script:State -and $script:State.ContainsKey('LogQueue')) {
        $script:State.LogQueue.Enqueue($entry)
    }

    $col = switch ($Level) {
        'ERROR' { 'Red' }
        'WARN'  { 'Yellow' }
        default { 'DarkCyan' }
    }

    try { Write-Host $entry -ForegroundColor $col } catch {}
}

function _TraceDiscordDeliveryDecision {
    param(
        [string]$Action,
        [string]$Method = '',
        [string]$Reason = '',
        [string]$Content = ''
    )

    $preview = '""'
    if (-not [string]::IsNullOrWhiteSpace($Content)) {
        $safePreview = $Content -replace "(`r`n|`n|`r)", ' '
        $safePreview = $safePreview -replace '\s+', ' '
        $safePreview = $safePreview.Trim()
        if ($safePreview.Length -gt 140) {
            $safePreview = $safePreview.Substring(0, 140) + '...'
        }
        $safePreview = '"' + $safePreview.Replace('"', "'") + '"'
        $preview = $safePreview
    }

    $safeReason = '""'
    if (-not [string]::IsNullOrWhiteSpace($Reason)) {
        $safeReason = '"' + $Reason.Trim().Replace('"', "'") + '"'
    }

    $message =
        'DISCORD delivery ' +
        'action=' + $(if ([string]::IsNullOrWhiteSpace($Action)) { 'observe' } else { $Action.Trim() }) + ' ' +
        'method=' + $(if ([string]::IsNullOrWhiteSpace($Method)) { '<none>' } else { $Method.Trim() }) + ' ' +
        'preview=' + $preview + ' ' +
        'reason=' + $safeReason

    _DLog $message -Level DEBUG
}

# -----------------------------------------------------------------------------
#  Webhook sender
# -----------------------------------------------------------------------------
function Send-WebhookMessage {
    param(
        [string]$WebhookUrl,
        [string]$Content,
        [int]$TimeoutMs = 0,
        [switch]$ReturnDetail,
        [object]$OperationContext = $null,
        [switch]$QueueDelivery
    )

    if (-not $WebhookUrl) { if($ReturnDetail){return $false};return }
    $effectiveTimeoutMs = if ($TimeoutMs -gt 0) { $TimeoutMs } else { $script:DefaultHttpTimeoutMs }
    $startedAt = Get-Date
    $confirmed=$false
    $httpOwner=New-EccHttpResourceScope discord_webhook $script:State

    try {
        if($OperationContext){$OperationContext.TraceDecision('discord-webhook-attempt',1)}
        $payload = @{ content = $Content } | ConvertTo-Json -Compress
        $req = [System.Net.HttpWebRequest]::Create($WebhookUrl)
        $req.Method      = 'POST'
        $req.ContentType = 'application/json'
        $req.UserAgent   = 'DiscordBot (Etherium Command Center, 1.0)'
        $req.Timeout = $effectiveTimeoutMs
        $req.ReadWriteTimeout = $effectiveTimeoutMs

        $bytes = [System.Text.Encoding]::UTF8.GetBytes($payload)
        $req.ContentLength = $bytes.Length

        $s = $req.GetRequestStream()
        Add-EccHttpResource $httpOwner requestStream $s
        $s.Write($bytes, 0, $bytes.Length)
        Close-EccHttpResource $httpOwner requestStream -ThrowOnFailure

        $resp = $req.GetResponse()
        Add-EccHttpResource $httpOwner response $resp
        $statusCode = ''
        $statusDesc = ''
        try { $statusCode = [int]$resp.StatusCode } catch { $statusCode = '' }
        try { $statusDesc = $resp.StatusDescription } catch { $statusDesc = '' }
        Close-EccHttpResource $httpOwner response -ThrowOnFailure
        $confirmed=$true
        if($OperationContext){$OperationContext.TraceDecision('discord-webhook-confirmed',1)}
        $elapsedMs = [int][Math]::Round(((Get-Date) - $startedAt).TotalMilliseconds)
        if(-not $QueueDelivery){_DLog "Webhook request returned; HTTP=$statusCode; elapsedMs=$elapsedMs; contentChars=$($Content.Length)." -Level DEBUG}
    }
    catch {
        $webhookError=$_;Set-EccHttpPrimary $httpOwner $webhookError
        $info=Get-EccHttpErrorInfo $httpOwner $webhookError
        if($OperationContext){$OperationContext.TraceDecision('discord-webhook-failed',1)}
        if(-not $QueueDelivery){
        $elapsedMs = [int][Math]::Round(((Get-Date) - $startedAt).TotalMilliseconds)
        try{_DLog "Webhook request failed; category=$($info.Kind); HTTP=$($info.Status); elapsedMs=$elapsedMs." -Level WARN}catch{}
        }
    }finally{Complete-EccHttpResourceScope $httpOwner}
    if($ReturnDetail){return $confirmed}
}

function _SendOutboundDiscordMessage {
    param(
        [string]$Token,
        [string]$ChannelId,
        [string]$WebhookUrl,
        [string]$Content,
        [int]$TimeoutMs = 0,
        [object]$OperationContext = $null,
        [switch]$QueueDelivery
    )
    if(-not $OperationContext){try{if($script:State.EccOperations){$OperationContext=$script:State.EccOperations.Manager.CreateCommandTrace()}}catch{}}
    $outboundClock=[Diagnostics.Stopwatch]::StartNew()
    if($OperationContext){$OperationContext.TraceDecision('discord-outbound-start',1)}
    try{
    if ([string]::IsNullOrWhiteSpace($Content)) {
        if($OperationContext){$OperationContext.TraceDecision('discord-outbound-blank',1)}
        if(-not $QueueDelivery){_TraceDiscordDeliveryDecision -Action 'skip' -Reason 'blank outbound Discord message was ignored' -Content $Content}
        return [ordered]@{ Success = $false; Method = '' }
    }

    if (-not [string]::IsNullOrWhiteSpace($Token) -and -not [string]::IsNullOrWhiteSpace($ChannelId)) {
        if($OperationContext){$OperationContext.TraceDecision('discord-bot-attempt',1)}
        if(-not $QueueDelivery){_TraceDiscordDeliveryDecision -Action 'attempt' -Method 'bot' -Reason 'attempting Discord bot-channel delivery first' -Content $Content}
        $sentViaBot = $false
        try {
            $sentViaBot = _SendBotMessage -Token $Token -ChannelId $ChannelId -Content $Content -TimeoutMs $TimeoutMs -QueueDelivery:$QueueDelivery
        } catch {
            $sentViaBot = $false
        }

        if ($sentViaBot) {
            if($OperationContext){$OperationContext.TraceDecision('discord-bot-confirmed',1)}
            if(-not $QueueDelivery){_TraceDiscordDeliveryDecision -Action 'deliver' -Method 'bot' -Reason 'Discord message delivered through the bot channel' -Content $Content}
            return [ordered]@{ Success = $true; Method = 'bot' }
        }

        if($OperationContext){$OperationContext.TraceDecision('discord-bot-failed',1)}
        if(-not $QueueDelivery){
            _DLog "Bot-channel delivery failed for outbound message. Falling back to webhook." -Level WARN
            _TraceDiscordDeliveryDecision -Action 'fallback' -Method 'webhook' -Reason 'bot-channel delivery failed; falling back to webhook delivery' -Content $Content
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($WebhookUrl)) {
        if($OperationContext -and $Token -and $ChannelId){$OperationContext.TraceDecision('discord-webhook-fallback',1)}
        if(-not $QueueDelivery){_TraceDiscordDeliveryDecision -Action 'attempt' -Method 'webhook' -Reason 'sending Discord message through webhook delivery' -Content $Content}
        $webhookConfirmed=Send-WebhookMessage -WebhookUrl $WebhookUrl -Content $Content -TimeoutMs $TimeoutMs -ReturnDetail -OperationContext $OperationContext -QueueDelivery:$QueueDelivery
        return [ordered]@{ Success = [bool]$webhookConfirmed; Method = 'webhook' }
    }

    if(-not $QueueDelivery){_TraceDiscordDeliveryDecision -Action 'drop' -Reason 'no Discord bot channel or webhook destination was configured' -Content $Content}
    if($OperationContext){$OperationContext.TraceDecision('discord-outbound-unconfigured',1)}
    return [ordered]@{ Success = $false; Method = '' }
    }finally{if($OperationContext){$OperationContext.TraceDecision('discord-outbound-ms',$outboundClock.ElapsedMilliseconds)}}
}

# -----------------------------------------------------------------------------
#  Flush webhook queue
# -----------------------------------------------------------------------------
function New-EccDiscordQueuePass {
    param([ValidateSet('webhook','outbox')][string]$Queue,[ValidateSet('active','shutdown_drain','listener_terminal')][string]$Phase='active')
    $pass=@{Queue=$Queue;Phase=$Phase;Outcome='interrupted';Clock=[Diagnostics.Stopwatch]::StartNew();Reported=@{};Counted=$false;IssueObserved=$false;LastCheckpointMs=0L}
    foreach($key in @('Dequeued','Confirmed','ConfirmedBot','ConfirmedWebhook','ConfirmedFallback','Failed','Unconfigured','Blank','Uncertain','Exceptions')){$pass[$key]=0L;$pass.Reported[$key]=0L}
    return $pass
}

function Complete-EccDiscordQueuePass {
    param([hashtable]$Pass,$Queue,[long]$NowMilliseconds=-1)
    try{
        if(-not $script:QueueHealth){$script:QueueHealth=@{Session=[guid]::NewGuid().ToString('N');Clock=[Diagnostics.Stopwatch]::StartNew();Queues=@{}}}
        $owner=$script:QueueHealth
        if(-not $owner.Queues.ContainsKey($Pass.Queue)){
            $totals=@{Passes=0L;HadIssue=$false;LastNoticeMs=0L;SuppressedObservations=0L}
            foreach($key in @('Dequeued','Confirmed','ConfirmedBot','ConfirmedWebhook','ConfirmedFallback','Failed','Unconfigured','Blank','Uncertain','Exceptions')){$totals[$key]=0L}
            $owner.Queues[$Pass.Queue]=$totals
        }
        $totals=$owner.Queues[$Pass.Queue]
        if(-not $Pass.Counted){$totals.Passes++;$Pass.Counted=$true}
        $remaining=$null
        if($null -ne $Queue){try{
            # A PowerShell property getter can yield null after an error. Casting
            # null directly to long would invent an empty queue.
            $observedCount=$Queue.Count
            if(($observedCount -is [int] -or $observedCount -is [long]) -and $observedCount -ge 0){$remaining=[long]$observedCount}
        }catch{}}
        $now=if($NowMilliseconds -ge 0){$NowMilliseconds}else{$owner.Clock.ElapsedMilliseconds}
        $issue=$Pass.Failed+$Pass.Unconfigured+$Pass.Uncertain+$Pass.Exceptions -gt 0
        $transition='none'
        if($issue){
            if(-not $totals.HadIssue){$transition='first_issue';$totals.LastNoticeMs=$now}
            elseif($now-$totals.LastNoticeMs -ge 30000){$transition='summary';$totals.LastNoticeMs=$now}
            else{$totals.SuppressedObservations++}
            $totals.HadIssue=$true
        }elseif($totals.HadIssue -and $Pass.Confirmed -gt 0){$transition='qualified_return';$totals.HadIssue=$false}
        $row=@{session=$owner.Session;queue=$Pass.Queue;phase=$Pass.Phase;outcome=$Pass.Outcome;transition=$transition;queueAvailable=($null -ne $Queue);remaining=$remaining;passes=$totals.Passes;suppressedObservations=$totals.SuppressedObservations;elapsedMs=$Pass.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o')}
        foreach($key in @('Dequeued','Confirmed','ConfirmedBot','ConfirmedWebhook','ConfirmedFallback','Failed','Unconfigured','Blank','Uncertain','Exceptions')){
            $totals[$key]+=$Pass[$key]-$Pass.Reported[$key];$Pass.Reported[$key]=$Pass[$key]
            $row['pass'+$key]=$Pass[$key];$row['total'+$key]=$totals[$key]
        }
        $snapshots=@{}
        foreach($kind in @('webhook','outbox')){if($script:State.DiscordQueueHealth -and $script:State.DiscordQueueHealth[$kind]){$snapshots[$kind]=$script:State.DiscordQueueHealth[$kind]}}
        $snapshots[$Pass.Queue]=$row;$script:State.DiscordQueueHealth=$snapshots
        if($Pass.Dequeued -gt 0 -or $Pass.Phase -ne 'active' -or $Pass.Outcome -eq 'interrupted'){
            try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::DiscordQueueOutcome($row)}}catch{}
        }
        if($transition -ne 'none'){
            $level=if($transition -eq 'qualified_return'){'INFO'}else{'WARN'}
            try{_DLog "Outbound $($Pass.Queue) queue $transition; dequeued=$($totals.Dequeued); senderConfirmed=$($totals.Confirmed); failed=$($totals.Failed); unconfigured=$($totals.Unconfigured); uncertain=$($totals.Uncertain); suppressedObservations=$($totals.SuppressedObservations). Dequeued items are not requeued; remote visibility remains unknown." -Level $level}catch{}
        }
        if($Pass.Phase -eq 'listener_terminal' -and $remaining -gt 0){try{_DLog "Listener ended with $remaining $($Pass.Queue) items still queued at this observation; their send outcome is unknown." -Level WARN}catch{}}
    }catch{} # Optional accounting must not replace a send/drain result or its error.
}

function Update-EccDiscordQueueProgress {
    param([hashtable]$Pass,$Queue)
    try{
        $issue=$Pass.Failed+$Pass.Unconfigured+$Pass.Uncertain+$Pass.Exceptions -gt 0
        if(($issue -and -not $Pass.IssueObserved) -or $Pass.Dequeued % 64 -eq 0 -or $Pass.Clock.ElapsedMilliseconds-$Pass.LastCheckpointMs -ge 30000){
            $Pass.IssueObserved=$Pass.IssueObserved -or $issue
            $Pass.LastCheckpointMs=$Pass.Clock.ElapsedMilliseconds;$Pass.Outcome='in_progress'
            Complete-EccDiscordQueuePass $Pass $Queue
        }
    }catch{}
}

function Complete-EccDiscordQueueRemainders {
    foreach($kind in @('webhook','outbox')){
        try{
            # Direct assignment preserves the queue object; an if-expression
            # would enumerate it and turn an empty queue into null.
            $queue=$script:State.WebhookQueue
            if($kind -eq 'outbox'){$queue=$script:State.DiscordOutbox}
            $pass=New-EccDiscordQueuePass $kind listener_terminal
            $pass.Outcome=if($null -ne $queue){'not_drained'}else{'unavailable'}
            Complete-EccDiscordQueuePass $pass $queue
        }catch{}
    }
}

function _FlushDiscordOutbox {
    param([string]$Token,[string]$ChannelId,[int]$TimeoutMs=0,
          [ValidateSet('active','shutdown_drain')][string]$Phase='active')
    $queue=$script:State.DiscordOutbox;$pass=New-EccDiscordQueuePass outbox $Phase
    try{
        if($null -eq $queue){$pass.Outcome='unavailable';return}
        $out=$null
        while($queue.TryDequeue([ref]$out)){
            $pass.Dequeued++;$accounted=$false
            try{
                if([string]::IsNullOrWhiteSpace($out)){$pass.Blank++;$accounted=$true;Update-EccDiscordQueueProgress $pass $queue;continue}
                $ok=_SendBotMessage -Token $Token -ChannelId $ChannelId -Content $out -TimeoutMs $TimeoutMs -QueueDelivery
                if($ok -isnot [bool]){$pass.Uncertain++}
                elseif($ok -eq $true){$pass.Confirmed++;$pass.ConfirmedBot++}
                elseif(-not $Token -or -not $ChannelId){$pass.Unconfigured++}
                else{$pass.Failed++}
                $accounted=$true
                Update-EccDiscordQueueProgress $pass $queue
                Start-Sleep -Milliseconds 1100
            }catch{$pass.Exceptions++;if(-not $accounted){$pass.Uncertain++};throw}
        }
        $pass.Outcome='completed'
    }catch{if($pass.Exceptions -eq 0){$pass.Exceptions++};$pass.Outcome='interrupted';throw}
    finally{Complete-EccDiscordQueuePass $pass $queue}
}

function _FlushWebhooks {
    param(
        [string]$Token = '',
        [string]$ChannelId = '',
        [string]$WebhookUrl,
        [int]$TimeoutMs = 0,
        [object]$OperationContext = $null,
        [ValidateSet('active','shutdown_drain')][string]$Phase='active'
    )

    $queue=$script:State.WebhookQueue;$pass=New-EccDiscordQueuePass webhook $Phase
    $flushClock=[Diagnostics.Stopwatch]::StartNew();$flushed=0
    try{
    $item = $null
    if($null -eq $queue){$pass.Outcome='unavailable';return}
    while ($queue.TryDequeue([ref]$item)) {
        $pass.Dequeued++;$accounted=$false
        try{
        if(-not $OperationContext){try{if($script:State.EccOperations){$OperationContext=$script:State.EccOperations.Manager.CreateCommandTrace()}}catch{}}
        $flushed++
        if($OperationContext){$OperationContext.TraceDecision('discord-queue-dequeued',1)}
        if([string]::IsNullOrWhiteSpace($item)){$pass.Blank++;$accounted=$true}
        $delivery = _SendOutboundDiscordMessage -Token $Token -ChannelId $ChannelId -WebhookUrl $WebhookUrl -Content $item -TimeoutMs $TimeoutMs -OperationContext $OperationContext -QueueDelivery
        if(-not $accounted){
            if($null -eq $delivery -or $delivery.Success -isnot [bool] -or ($delivery.Success -eq $true -and $delivery.Method -notin @('bot','webhook'))){$pass.Uncertain++}
            elseif($delivery.Success -eq $true){
                $pass.Confirmed++
                if($delivery.Method -eq 'bot'){$pass.ConfirmedBot++}
                elseif($delivery.Method -eq 'webhook'){$pass.ConfirmedWebhook++;if(-not [string]::IsNullOrWhiteSpace($Token) -and -not [string]::IsNullOrWhiteSpace($ChannelId)){$pass.ConfirmedFallback++}}
            }elseif(([string]::IsNullOrWhiteSpace($Token) -or [string]::IsNullOrWhiteSpace($ChannelId)) -and [string]::IsNullOrWhiteSpace($WebhookUrl)){$pass.Unconfigured++}
            else{$pass.Failed++}
            $accounted=$true
        }
        Update-EccDiscordQueueProgress $pass $queue
        if ($delivery.Method -eq 'bot') {
            Start-Sleep -Milliseconds 1100
        } else {
            Start-Sleep -Milliseconds 300
        }
        }catch{$pass.Exceptions++;if(-not $accounted){$pass.Uncertain++};throw}
    }
    $pass.Outcome='completed'
    }catch{if($pass.Exceptions -eq 0){$pass.Exceptions++};$pass.Outcome='interrupted';throw}
    finally{
        try{if($OperationContext -and $flushed -gt 0){$OperationContext.TraceDecision('discord-flush-count',$flushed);$OperationContext.TraceDecision('discord-flush-ms',$flushClock.ElapsedMilliseconds)}}
        catch{$pass.Exceptions++;$pass.Outcome='interrupted';throw}
        finally{Complete-EccDiscordQueuePass $pass $queue}
    }
}

# -----------------------------------------------------------------------------
#  Parse commands like: !PZstart or !PZ start
# -----------------------------------------------------------------------------
function _ParseCommand {
    param([string]$Content, [string]$BotPrefix, [switch]$ExplainAmbiguity)

    # Case-insensitive prefix check
    if (-not $Content.StartsWith($BotPrefix,[StringComparison]::OrdinalIgnoreCase)) { return $null }

    $rest = $Content.Substring($BotPrefix.Length).Trim()

    # Global discovery does not require a game prefix or any loaded profiles.
    if ($rest -iin @('commands','help')) {
        return @{ GamePrefix = ''; Command = $rest.ToLowerInvariant(); Global = $true }
    }

    # Get list of available game prefixes
    if ($null -eq $script:State -or $null -eq $script:State.Profiles) {
        return $null
    }

    $availablePrefixes = @($script:State.Profiles.Keys)

    # Never let a longer prefix turn one server's restart into another's start.
    # Test every possible split before aliases, permissions or cooldowns.
    $candidate=$null
    foreach ($knownPrefix in $availablePrefixes) {

        # Case 1: "!PZ restart" or "!pz RESTART" (with space between prefix and command)
        # Use (?i) for case-insensitive regex
        if ($rest -match "(?i)^$([regex]::Escape($knownPrefix))\s+([A-Za-z]+)$") {
            return @{
                GamePrefix = $knownPrefix      # always stored uppercase in Profiles dict
                Command    = $Matches[1].ToLowerInvariant()
            }
        }

        # Case 2: "!PZrestart" or "!pzRESTART" (no space - prefix glued to command)
        if ($rest.StartsWith($knownPrefix,[StringComparison]::OrdinalIgnoreCase)) {
            $afterPrefix = $rest.Substring($knownPrefix.Length)
            if ($afterPrefix -match '^([A-Za-z]+)$') {
                if($candidate){
                    if($ExplainAmbiguity){return @{Ambiguous=$true}}
                    return $null
                }
                $candidate=@{
                    GamePrefix = $knownPrefix
                    Command    = $afterPrefix.ToLowerInvariant()
                }
            }
        }
    }

    return $candidate
}

# -----------------------------------------------------------------------------
#  Build help from the same command maps used by Invoke-ProfileCommand.
#  CommandCatalog.json describes the GUI console, not Discord's accepted keys.
# -----------------------------------------------------------------------------
function _GetHelpMessages {
    param([string]$BotPrefix = '!')

    # Global help works even before any game profiles have been loaded.
    # Keep the two short pages independent of the number of configured games.
    $intro = New-DiscordSystemMessage -Event 'help'
    $pageOne = @(
        $intro
        ''
        '**Using the command desk**'
        'I manage the game servers from Etherium Command Center. Send your requests in this bot command channel.'
        ''
        ('1. Send `{0}Commands` to see the loaded games, their prefixes, and available commands with descriptions.' -f $BotPrefix)
        ('2. Use `{0}PREFIX command`, replacing PREFIX with the game prefix from that list and command with a listed action.' -f $BotPrefix)
        ('   Example format: if SF lists status, send `{0}SF status` to check Satisfactory.' -f $BotPrefix)
        '3. Send one command per message. Uppercase or lowercase both work; do not type the backticks.'
        '4. To play, send that game''s start command, then wait for its [JOINABLE] report before connecting in the game.'
        ''
        'Use the server address and password supplied by your host. A Discord command does not connect your game for you.'
        ('Send `{0}Help` to read this guide again.' -f $BotPrefix)
    )
    $pageTwo = @(
        '[HELP] Reading my reports and getting unstuck'
        ''
        '**Common actions**'
        'start: launch the server. status: check its current state. players: request connected player names or a count.'
        'save: request a world save. stop: begin shutdown. restart: stop and start again. Stops and restarts affect everyone on that server.'
        ('Only use actions listed for your game in `{0}Commands`; some games offer extra commands.' -f $BotPrefix)
        ''
        '**What the labels mean**'
        '[RECEIVED]: I got your request; it is not a completion report.'
        '[STARTING]: the game is starting. [JOINABLE]: it is ready to accept players. A running process alone does not prove readiness.'
        '[SAVING] / [AUTOSAVE SENT]: a save request was sent; that alone does not confirm the world finished saving.'
        '[ON SHIFT] / [OFF SHIFT]: my Discord desk signing in or out, not the status of every game server.'
        '[COOLDOWN]: wait the stated number of seconds before repeating that command.'
        '[BLOCKED] / [ERROR] / [WARNING]: read the details; the request may need attention from the server host.'
        ''
        '**No reply?**'
        ('Check that you are in the bot command channel, used the configured prefix ({0}), and copied a game prefix and action from `{0}Commands`.' -f $BotPrefix)
        'If my desk is off shift, wait for it to return. If a request still gets no reply, ask the server host to check ECC.'
    )
    $pageOne -join "`n"
    $pageTwo -join "`n"
}

function _GetCommandListMessages {
    param([string]$BotPrefix = '!')

    $descriptions = @{
        start   = 'Start the server.'
        stop    = 'Begin the server shutdown sequence.'
        restart = 'Stop and restart the server.'
        save    = 'Request a world save.'
        status  = 'Show the current server status.'
        players = 'Show connected player names or count.'
        info    = 'Query server information.'
        version = 'Show the server version.'
    }
    $sections = New-Object 'System.Collections.Generic.List[string]'
    $lines = New-Object 'System.Collections.Generic.List[string]'
    $lines.Add((New-DiscordSystemMessage -Event 'commands'))
    $lines.Add(('Global: `{0}Commands` - list commands for every loaded profile.' -f $BotPrefix))
    $lines.Add(('Getting started: `{0}Help` - learn how to use my command desk.' -f $BotPrefix))
    $lines.Add('Send me one command at a time. Uppercase or lowercase both work.')
    $profiles = $script:State.Profiles
    if (-not $profiles -or $profiles.Count -eq 0) {
        $lines.Add('I have no game profiles loaded at this desk.')
        $sections.Add(($lines -join "`n"))
    } else {
        $sections.Add(($lines -join "`n"))
        foreach ($prefix in @($profiles.Keys | Sort-Object)) {
            $lines = New-Object 'System.Collections.Generic.List[string]'
            $profile = $profiles[$prefix]
            $name = ([string]$profile.GameName -replace '[\r\n`*_~|<>@]', ' ').Trim()
            if ($name.Length -gt 120) { $name = $name.Substring(0, 120) }
            $lines.Add(('**{0} ({1})**' -f $name, $prefix))
            $commands = $profile.Commands
            $keys = @()
            if ($commands -is [System.Collections.IDictionary]) {
                $keys = @($commands.Keys | Where-Object { $null -ne $commands[$_] })
            } elseif ($commands -is [System.Management.Automation.PSCustomObject]) {
                $keys = @($commands.PSObject.Properties | Where-Object { $null -ne $_.Value } | ForEach-Object { $_.Name })
            }
            # Match the parser's command syntax and existing blocked commands.
            $keys = @($keys | Where-Object {
                $_ -match '^[A-Za-z]+$' -and $_ -notmatch '^(kick|ban|tp|teleport|op|deop|whitelist|give|take)$'
            } | Sort-Object -Unique)
            if ($keys.Count -eq 0) {
                $lines.Add('I have no usable Discord commands configured for this profile.')
            } else {
                foreach ($key in $keys) {
                    $commandName = $key.ToLowerInvariant()
                    $description = if ($descriptions.ContainsKey($commandName)) {
                        $descriptions[$commandName]
                    } else {
                        'Run this profile''s configured command.'
                    }
                    $lines.Add(('`{0}{1} {2}` - {3}' -f $BotPrefix, $prefix, $commandName, $description))
                }
            }
            $sections.Add(($lines -join "`n"))
        }
    }

    # Keep each ordinary game section together, leaving room below Discord's
    # message limit. Oversized custom profiles still retain every command.
    $page = ''
    foreach ($section in $sections) {
        if ($page.Length -gt 0 -and ($page.Length + 2 + $section.Length) -gt 1900) {
            $page
            $page = ''
        }
        if ($section.Length -le 1900) {
            if ($page.Length -gt 0) { $page += "`n`n" }
            $page += $section
            continue
        }
        foreach ($line in ($section -split "`n")) {
            if ($page.Length -gt 0 -and ($page.Length + 1 + $line.Length) -gt 1900) {
                $page
                $page = ''
            }
            $remaining = $line
            while ($remaining.Length -gt 1900) {
                $remaining.Substring(0, 1900)
                $remaining = $remaining.Substring(1900)
            }
            if ($page.Length -gt 0) { $page += "`n" }
            $page += $remaining
        }
    }
    if ($page.Length -gt 0) { $page }
}

# -----------------------------------------------------------------------------
#  Command cooldown table
#  Key: "GAMEPREFIX_commandname"  Value: DateTime of last execution
# -----------------------------------------------------------------------------
$script:CooldownTable = [hashtable]::Synchronized(@{})

$script:CooldownSeconds = @{
    'start'   = 60
    'stop'    = 60
    'restart' = 60
    'save'    = 30
    'status'  = 5
}
$script:CooldownDefault = 10   # fallback for any custom command

function _GetCooldown {
    param([string]$CmdName)
    if ($script:CooldownSeconds.ContainsKey($CmdName)) {
        return $script:CooldownSeconds[$CmdName]
    }
    return $script:CooldownDefault
}

function _CheckCooldown {
    param([string]$GamePrefix, [string]$CmdName)
    $key      = "${GamePrefix}_${CmdName}"
    $cooldown = _GetCooldown -CmdName $CmdName
    $now      = Get-Date

    if ($script:CooldownTable.ContainsKey($key)) {
        $elapsed = ($now - $script:CooldownTable[$key]).TotalSeconds
        if ($elapsed -lt $cooldown) {
            $remaining = [Math]::Ceiling($cooldown - $elapsed)
            return @{ OnCooldown = $true; Remaining = $remaining; Cooldown = $cooldown }
        }
    }
    return @{ OnCooldown = $false; Remaining = 0; Cooldown = $cooldown }
}

function _SetCooldown {
    param([string]$GamePrefix, [string]$CmdName)
    $key = "${GamePrefix}_${CmdName}"
    $script:CooldownTable[$key] = Get-Date
}

function _GetRequesterLabel {
    param([object]$Msg)

    try {
        if ($Msg) {
            $displayName = ''
            try {
                if ($Msg.member -and $Msg.member.nick) {
                    $displayName = "$($Msg.member.nick)".Trim()
                }
            } catch { $displayName = '' }

            if ([string]::IsNullOrWhiteSpace($displayName)) {
                try {
                    if ($Msg.author -and $Msg.author.global_name) {
                        $displayName = "$($Msg.author.global_name)".Trim()
                    }
                } catch { $displayName = '' }
            }

            if ([string]::IsNullOrWhiteSpace($displayName)) {
                try {
                    if ($Msg.author -and $Msg.author.username) {
                        $displayName = "$($Msg.author.username)".Trim()
                    }
                } catch { $displayName = '' }
            }

            if (-not [string]::IsNullOrWhiteSpace($displayName)) {
                return "@$displayName"
            }
        }
    } catch { }

    return 'there'
}

function _SetDiscordCommandContext {
    param(
        [string]$GamePrefix,
        [string]$CommandName
    )

    if (-not $script:State -or [string]::IsNullOrWhiteSpace($GamePrefix) -or [string]::IsNullOrWhiteSpace($CommandName)) {
        return
    }

    if (-not $script:State.ContainsKey('DiscordCommandContext') -or $null -eq $script:State.DiscordCommandContext) {
        $script:State['DiscordCommandContext'] = [hashtable]::Synchronized(@{})
    }

    $key = $GamePrefix.ToUpperInvariant()
    $ttlSeconds = switch ($CommandName.ToLowerInvariant()) {
        'start'   { 180 }
        'stop'    { 180 }
        'restart' { 240 }
        default   { 60 }
    }

    $script:State.DiscordCommandContext[$key] = [ordered]@{
        Command   = $CommandName.ToLowerInvariant()
        ExpiresAt = (Get-Date).AddSeconds($ttlSeconds)
        Source    = 'Discord'
    }
}

function _ProcessMessage {
    param([object]$Msg, [string]$BotUserId)

    if ($Msg.author.bot -or $Msg.author.id -eq $BotUserId) {
        $user = if ($Msg.author.username) { $Msg.author.username } else { 'Bot' }
        $content = if ($Msg.content) { $Msg.content } else { '' }
        _DLog "Bot message from ${user}: $content"
        return
    }

    $settings = $script:State.Settings
    $botPrefix = if ($settings.CommandPrefix) { $settings.CommandPrefix } else { '!' }
    $token = if ($settings.BotToken) { $settings.BotToken } else { '' }
    $channelId = if ($settings.MonitorChannelId) { $settings.MonitorChannelId } else { '' }

    _DLog "Message received: '$($Msg.content)' from $($Msg.author.username), looking for prefix: '$botPrefix'"

    $parsed = _ParseCommand -Content $Msg.content -BotPrefix $botPrefix
    if (-not $parsed) {
        _DLog "Command parse failed for: '$($Msg.content)'"
        return
    }

    $commandTrace=$null
    try{if($script:State.EccOperations -and $script:State.EccOperations.Manager){$commandTrace=$script:State.EccOperations.Manager.CreateCommandTrace()}}catch{}
    $discordCommandClock=[Diagnostics.Stopwatch]::StartNew()
    if($commandTrace){$commandTrace.TraceDecision('discord-command-recognized',1)}
    try{
    $gamePrefix = $parsed.GamePrefix
    $cmdName    = $parsed.Command

    if ($parsed.Global -and $cmdName -in @('commands','help')) {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-global',1)}
        $globalLabel = if ($cmdName -eq 'help') { 'Help' } else { 'Commands' }
        $cooldown = _CheckCooldown -GamePrefix '__ECC_GLOBAL__' -CmdName $cmdName
        if ($cooldown.OnCooldown) {
            $script:State.WebhookQueue.Enqueue((New-DiscordSystemMessage -Event 'cooldown' -Values @{ Command = "${botPrefix}${globalLabel}"; WaitSeconds = $cooldown.Remaining }))
        } else {
            $pages = if ($cmdName -eq 'help') { @(_GetHelpMessages -BotPrefix $botPrefix) } else { @(_GetCommandListMessages -BotPrefix $botPrefix) }
            foreach ($page in $pages) {
                $script:State.WebhookQueue.Enqueue($page)
            }
            _SetCooldown -GamePrefix '__ECC_GLOBAL__' -CmdName $cmdName
        }
        if($commandTrace){$commandTrace.TraceDecision('discord-command-flush-attempt',1)}
        _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $settings.WebhookUrl -TimeoutMs (_GetDiscordHttpTimeoutMs) -OperationContext $commandTrace
        return
    }

    _DLog "Command parsed! GamePrefix=$gamePrefix, Command=$cmdName"

    # Safety enforcement
    if ($cmdName -match '^(kick|ban|tp|teleport|op|deop|whitelist|give|take)$') {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-blocked',1)}
        _DLog "Blocked unsafe command: $cmdName" -Level WARN
        $script:State.WebhookQueue.Enqueue((New-DiscordSystemMessage -Event 'command_blocked' -Values @{ Command = "'$cmdName'" }))
        return
    }

    if (-not $script:State.Profiles.ContainsKey($gamePrefix)) {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-profile-missing',1)}
        $availablePrefixes = @($script:State.Profiles.Keys) -join ', '
        _DLog "Unknown prefix '$gamePrefix'. Available: $availablePrefixes" -Level WARN
        $script:State.WebhookQueue.Enqueue((New-DiscordSystemMessage -Event 'unknown_profile' -Values @{ GamePrefix = "'$gamePrefix'"; Available = $availablePrefixes }))
        return
    }

    _DLog "Profile found for $gamePrefix, invoking command: $cmdName"
    $requesterLabel = _GetRequesterLabel -Msg $Msg

    # Cooldown check
    $cooldownResult = _CheckCooldown -GamePrefix $gamePrefix -CmdName $cmdName
    if ($cooldownResult.OnCooldown) {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-cooldown',1)}
        $msg = (New-DiscordSystemMessage -Event 'cooldown' -Values @{ Command = "${botPrefix}${gamePrefix} ${cmdName}"; WaitSeconds = $cooldownResult.Remaining })
        _DLog $msg -Level WARN
        $script:State.WebhookQueue.Enqueue($msg)
        return
    }

    # Mark a pending "players" request so the log tailer can respond with names
    if ($cmdName -eq 'players') {
        if (-not $script:State.ContainsKey('PlayersRequests')) {
            $script:State['PlayersRequests'] = [hashtable]::Synchronized(@{})
        }
        $script:State.PlayersRequests[$gamePrefix] = @{
            Source = 'Discord'
            RequestedAt = Get-Date
        }
    }

    # ── Immediate acknowledgement ─────────────────────────────────────────────
    # Send this BEFORE the command runs so users aren't staring at silence
    $profile = $script:State.Profiles[$gamePrefix]
    $gameName = $profile.GameName
    $ackMsg = switch ($cmdName) {
        'start'   { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_start'   -Values @{ Requester = $requesterLabel } }
        'stop'    { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_stop'    -Values @{ Requester = $requesterLabel } }
        'restart' { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_restart' -Values @{ Requester = $requesterLabel } }
        'save'    { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_save'    -Values @{ Requester = $requesterLabel } }
        'status'  { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_status'  -Values @{ Requester = $requesterLabel } }
        default   { New-DiscordGameMessage -Profile $profile -Prefix $gamePrefix -Event 'received_command' -Values @{ Requester = $requesterLabel; Command = "'$cmdName'" } }
    }
    $script:State.WebhookQueue.Enqueue($ackMsg)
    if($commandTrace){$commandTrace.TraceDecision('discord-command-ack-queued',1)}
    # Flush immediately so it hits Discord right now, not on the next poll tick
    $webhookUrl = $script:State.Settings.WebhookUrl
    $httpTimeoutMs = _GetDiscordHttpTimeoutMs
    if ($webhookUrl) {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-flush-attempt',1)}
        _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhookUrl -TimeoutMs $httpTimeoutMs -OperationContext $commandTrace
    }

    $result=$null
    try {
        if ($cmdName -in @('start', 'stop', 'restart')) {
            _SetDiscordCommandContext -GamePrefix $gamePrefix -CommandName $cmdName
        }
        # Pass SharedState to Invoke-ProfileCommand
        $result = Invoke-ProfileCommand -Prefix $gamePrefix -CommandName $cmdName -SharedState $script:State -OperationContext $commandTrace -DiscordReply
        $sendResultMessage = $true
        if ($null -ne $result.SendResultMessage) {
            try { _DLog "Command executed: $($result.Message)" } catch {}
            $sendResultMessage=$result.SendResultMessage
            # A restart that encountered an existing process already performed
            # work. Keep the usual cooldown even though no replacement launched.
            if ($result.Success -or $result.AlreadyRunning) {
                try { _SetCooldown -GamePrefix $gamePrefix -CmdName $cmdName }
                catch { try { _DLog 'Could not record the lifecycle command cooldown.' -Level WARN } catch {} }
            }
        } else {
            _DLog "Command executed: $($result.Message)"
            if ($cmdName -in @('start', 'stop', 'restart')) { $sendResultMessage = ($result.Success -ne $true) }
        }
        if ($sendResultMessage) {
            $script:State.WebhookQueue.Enqueue($result.Message)
            if($commandTrace){$commandTrace.TraceDecision('discord-command-result-queued',1)}
        }
        if(-not $sendResultMessage -and $commandTrace){$commandTrace.TraceDecision('discord-command-result-suppressed',1)}
        # Flush immediately so the result appears without waiting for next poll
        if ($webhookUrl) {
            if($commandTrace){$commandTrace.TraceDecision('discord-command-flush-attempt',1)}
            _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhookUrl -TimeoutMs $httpTimeoutMs -OperationContext $commandTrace
        }
        if ($null -eq $result.SendResultMessage -and $null -ne $result.Success -and [bool]$result.Success) {
            _SetCooldown -GamePrefix $gamePrefix -CmdName $cmdName
        }
    }
    catch {
        if($commandTrace){$commandTrace.TraceDecision('discord-command-threw',1)}
        if ($null -ne $result.SendResultMessage) {
            # Enqueue or flush can throw after admission. Do not publish a
            # second reply or describe a returned lifecycle action as failed.
            try { _DLog 'A profile lifecycle command returned. Its reply processing was interrupted. Discord delivery is unconfirmed.' -Level WARN } catch {}
            return
        }
        $action=$_.Exception.Data['EccProfileLifecycleAction']
        if ($action -in @('Start','Stop','Restart')) {
            $notice="[WARNING] $action for $gameName was interrupted. Check the current process and Program Log before retrying."
            try { _DLog $notice -Level WARN } catch {}
            try {
                $script:State.WebhookQueue.Enqueue($notice)
                if ($webhookUrl) { _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhookUrl -TimeoutMs $httpTimeoutMs -OperationContext $commandTrace }
            } catch {
                try { _DLog 'Discord delivery of the interrupted lifecycle warning is unconfirmed.' -Level WARN } catch {}
            }
            return
        }
        _DLog "Routing error: $_" -Level ERROR
        $script:State.WebhookQueue.Enqueue((New-DiscordSystemMessage -Event 'command_error' -Values @{ Reason = "$_" }))
        if ($webhookUrl) {
            if($commandTrace){$commandTrace.TraceDecision('discord-command-flush-attempt',1)}
            _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhookUrl -TimeoutMs $httpTimeoutMs -OperationContext $commandTrace
        }
    }
    }finally{if($commandTrace){$commandTrace.TraceDecision('discord-command-ms',$discordCommandClock.ElapsedMilliseconds)}}

}

# -----------------------------------------------------------------------------
#  Fetch new messages
# -----------------------------------------------------------------------------
function _GetNewMessages {
    param(
        [string]$Token,
        [string]$ChannelId,
        [string]$AfterMessageId,
        [int]$TimeoutMs = 0,
        [hashtable]$Outcome
    )

    $path = "/channels/$ChannelId/messages?limit=10"
    if ($AfterMessageId) { $path += "&after=$AfterMessageId" }

    $request=@{outcome='transport_failure';statusCode=$null}
    $json = _DiscordRequest -Path $path -Token $Token -TimeoutMs $TimeoutMs -PollOutcome $request
    if($null -ne $Outcome){$Outcome.retryAfter=$request.retryAfter}
    if($null -ne $Outcome){$Outcome.outcome=$request.outcome;$Outcome.statusCode=$request.statusCode;$Outcome.messages=$null}
    if($request.outcome -ne 'returned'){return @()}

    try {
        if([string]::IsNullOrWhiteSpace($json) -or $json.TrimStart()[0] -ne '['){throw 'Expected a message array.'}
        # WinPS 5.1 emits an array as one pipeline object. Assign before
        # expanding so [] stays empty rather than becoming one invalid row.
        $parsed = $json | ConvertFrom-Json -ErrorAction Stop
        $msgs = @($parsed)
        if($msgs.Count -eq 0 -and $json -notmatch '^\s*\[\s*\]\s*$'){throw 'Nonempty response did not contain messages.'}
        foreach($msg in $msgs){if($null -eq $msg -or [string]$msg.id -notmatch '^[0-9]{1,20}$'){throw 'Invalid message identity.'}}
        if($null -ne $Outcome){$Outcome.outcome=if($msgs.Count){'messages'}else{'empty'};$Outcome.messages=$msgs.Count}
        return $msgs
    }
    catch {if($null -ne $Outcome){$Outcome.outcome='parse_failure';$Outcome.messages=$null};return @()}
}

# -----------------------------------------------------------------------------
#  Get bot user ID
# -----------------------------------------------------------------------------
function _GetBotUserId {
    param(
        [string]$Token,
        [int]$TimeoutMs = 0,
        [hashtable]$Outcome
    )

    $request=@{outcome='transport_failure';statusCode=$null}
    $json = _DiscordRequest -Path '/users/@me' -Token $Token -TimeoutMs $TimeoutMs -PollOutcome $request
    if($null -ne $Outcome){$Outcome.outcome=$request.outcome;$Outcome.statusCode=$request.statusCode;$Outcome.messages=$null}
    if($request.outcome -ne 'returned'){return ''}

    try {
        if([string]::IsNullOrWhiteSpace($json) -or $json.TrimStart()[0] -ne '{'){throw 'Expected bot identity.'}
        $id=($json | ConvertFrom-Json -ErrorAction Stop).id
        if([string]$id -notmatch '^[0-9]{1,20}$'){throw 'Invalid bot identity.'}
        if($null -ne $Outcome){$Outcome.outcome='identity_known'}
        return $id
    }
    catch {if($null -ne $Outcome){$Outcome.outcome='parse_failure'};return ''}
}

function New-EccDiscordPollHealth {
    $phases=@{}
    foreach($phase in @('identity','bootstrap','poll','handler')){
        $phases[$phase]=@{Outcome='unknown';Attempts=0L;Failures=0L;Consecutive=0L;Suppressed=0L;LastNoticeMs=0L;StatusCode=$null;Messages=$null;ObservedUtc=$null}
    }
    @{Session=[guid]::NewGuid().ToString('N');Clock=[Diagnostics.Stopwatch]::StartNew();Loop='initializing';Phases=$phases}
}

function Publish-EccDiscordPollHealth {
    param($Health,[string]$Phase='loop',[string]$Transition='none')
    try{
        $p=$Health.Phases
        $overall=if($Health.Loop -in @('failed','unconfigured')){'degraded'}elseif($p.identity.Outcome -in @('timeout','transport_failure','http_failure','parse_failure') -or $p.bootstrap.Outcome -in @('timeout','transport_failure','http_failure','parse_failure') -or $p.poll.Consecutive -gt 0 -or $p.handler.Consecutive -gt 0){'degraded'}elseif($p.identity.Outcome -eq 'identity_known' -and $p.bootstrap.Outcome -in @('empty','messages') -and $p.poll.Outcome -in @('empty','messages')){'healthy'}else{'unknown'}
        $row=@{session=$Health.Session;loop=$Health.Loop;overall=$overall;phase=$Phase;transition=$Transition;identity=$p.identity.Outcome;bootstrap=$p.bootstrap.Outcome;poll=$p.poll.Outcome;handler=$p.handler.Outcome}
        foreach($name in @('identity','bootstrap','poll','handler')){
            $item=$p[$name]
            foreach($key in @('Attempts','Failures','Consecutive','Suppressed','StatusCode','Messages','ObservedUtc')){$row[$name+$key]=$item[$key]}
        }
        # Replace one scalar snapshot atomically; readers never see in-place phase updates.
        $script:State.ListenerHealth=$row
        if($Transition -ne 'none' -and ('Ecc.Diagnostics' -as [type])){[Ecc.Diagnostics]::DiscordPollHealth($row)}
    }catch{}
}

function Update-EccDiscordPollHealth {
    param($Health,[ValidateSet('identity','bootstrap','poll','handler')][string]$Phase,[hashtable]$Outcome,[long]$NowMilliseconds=-1)
    $item=$Health.Phases[$Phase];$result=[string]$Outcome.outcome
    $item.Attempts++;$item.Outcome=$result;$item.StatusCode=$Outcome.statusCode;$item.Messages=$Outcome.messages;$item.ObservedUtc=[datetime]::UtcNow.ToString('o')
    $now=if($NowMilliseconds -ge 0){$NowMilliseconds}else{$Health.Clock.ElapsedMilliseconds}
    $failure=$result -in @('timeout','transport_failure','http_failure','parse_failure','handler_failure')
    $transition='none'
    if($failure){
        $item.Failures++;$item.Consecutive++
        if($item.Consecutive -eq 1){$transition='failure';$item.LastNoticeMs=$now}
        elseif($now-$item.LastNoticeMs -ge 30000){$transition='summary';$item.LastNoticeMs=$now}
        else{$item.Suppressed++}
    }elseif($result -in @('identity_known','empty','messages','handler_returned')){
        if($item.Consecutive -gt 0){$transition='recovery';$item.Consecutive=0L}
        elseif($item.Attempts -eq 1){$transition='observed'}
    }
    Publish-EccDiscordPollHealth $Health $Phase $transition
    if($transition -in @('failure','summary','recovery')){
        $level=if($transition -eq 'recovery'){'INFO'}else{'WARN'}
        try{_DLog "Listener $Phase $transition; outcome=$result; failures=$($item.Failures); suppressed=$($item.Suppressed). This does not confirm command delivery." -Level $level}catch{}
    }
}

# -----------------------------------------------------------------------------
#  MAIN LISTENER LOOP
# -----------------------------------------------------------------------------
function Start-DiscordListener {
    param([hashtable]$SharedState)

    Initialize-DiscordListener -SharedState $SharedState
    $health=New-EccDiscordPollHealth
    Publish-EccDiscordPollHealth $health loop initializing
    $SharedState['ListenerRunning']=$false
    try {

    Import-Module (Join-Path $script:ModuleRoot 'Logging.psm1')         -Force -ErrorAction Stop
    Import-Module (Join-Path $script:ModuleRoot 'ProfileManager.psm1') -Force -ErrorAction Stop
    Import-Module (Join-Path $script:ModuleRoot 'ServerManager.psm1')  -Force -ErrorAction Stop
    Initialize-ServerManager -SharedState $SharedState

    $settings  = $SharedState.Settings
    $token     = $settings.BotToken
    $channelId = $settings.MonitorChannelId
    $webhook   = $settings.WebhookUrl
    $interval  = if ($settings.PollIntervalSeconds) { [int]$settings.PollIntervalSeconds } else { 2 }
    $httpTimeoutMs = _GetDiscordHttpTimeoutMs

    if (-not $token)     { $health.Loop='unconfigured';_DLog 'No BotToken configured.' -Level WARN; return }
    if (-not $channelId) { $health.Loop='unconfigured';_DLog 'No MonitorChannelId configured.' -Level WARN; return }

    _DLog "Listener initializing (interval=${interval}s, timeout=${httpTimeoutMs}ms); remote polling health is not yet known."

    $identity=@{};$botUserId = _GetBotUserId -Token $token -TimeoutMs $httpTimeoutMs -Outcome $identity
    Update-EccDiscordPollHealth $health identity $identity

    # Seed last message ID
    $bootstrap=@{};$seed = @(_GetNewMessages -Token $token -ChannelId $channelId -AfterMessageId '' -TimeoutMs $httpTimeoutMs -Outcome $bootstrap)
    Update-EccDiscordPollHealth $health bootstrap $bootstrap
    $lastId = if ($seed.Count -gt 0) {
        ($seed | Sort-Object { [decimal]$_.id } | Select-Object -Last 1).id
    } else { '' }

    try { $SharedState['DiscordOfflineNoticeSent'] = $false } catch { }
    $onlineDelivery = _SendOutboundDiscordMessage -Token $token -ChannelId $channelId -WebhookUrl $webhook -Content (New-DiscordSystemMessage -Event 'online') -TimeoutMs $httpTimeoutMs
    if (-not $onlineDelivery.Success) {
        _DLog 'Failed to send online notification.' -Level WARN
    }
    $SharedState['ListenerRunning'] = $true
    $health.Loop='polling';Publish-EccDiscordPollHealth $health loop polling

    while (-not ($SharedState.ContainsKey('StopListener') -and $SharedState['StopListener'] -eq $true)) {
        Start-Sleep -Seconds $interval

        # Send GUI-originated messages queued by the ECC UI.
        _FlushDiscordOutbox -Token $token -ChannelId $channelId -TimeoutMs $httpTimeoutMs

        _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhook -TimeoutMs $httpTimeoutMs

        $poll=@{};$msgs = @(_GetNewMessages -Token $token -ChannelId $channelId -AfterMessageId $lastId -TimeoutMs $httpTimeoutMs -Outcome $poll)
        Update-EccDiscordPollHealth $health poll $poll
        try {
            if ($msgs.Count -gt 0) {
                $sorted = $msgs | Sort-Object { [decimal]$_.id }
                foreach ($msg in $sorted) {
                    _ProcessMessage -Msg $msg -BotUserId $botUserId
                }
                $lastId = ($sorted | Select-Object -Last 1).id
                Update-EccDiscordPollHealth $health handler @{outcome='handler_returned'}
            }
        }
        catch {
            Update-EccDiscordPollHealth $health handler @{outcome='handler_failure'}
        }
    }

    # A close request can arrive after the last regular outbox pass. Reload
    # leaves new UI messages queued for the replacement listener.
    if($SharedState.AppClosing -and $SharedState.DiscordOutbox.Count){
        try{_FlushDiscordOutbox -Token $token -ChannelId $channelId -TimeoutMs $httpTimeoutMs -Phase shutdown_drain}
        catch{
            # The queue pass already recorded the interrupted delivery. Do not
            # replay a possibly sent message or skip the independent webhook pass.
            try{_DLog 'Final outbox delivery interrupted. Check queue health for remaining messages.' -Level WARN}catch{}
        }
    }
    _FlushWebhooks -Token $token -ChannelId $channelId -WebhookUrl $webhook -TimeoutMs $httpTimeoutMs -Phase shutdown_drain

    $SharedState['ListenerRunning'] = $false
    # Send offline notification
    $offlineAlreadySent = $false
    try {
        if ($SharedState.ContainsKey('DiscordOfflineNoticeSent')) {
            $offlineAlreadySent = [bool]$SharedState['DiscordOfflineNoticeSent']
        }
    } catch { $offlineAlreadySent = $false }

    if (-not $offlineAlreadySent) {
        try { $SharedState['DiscordOfflineNoticeSent'] = $true } catch { }
        $offlineDelivery = _SendOutboundDiscordMessage -Token $token -ChannelId $channelId -WebhookUrl $webhook -Content (New-DiscordSystemMessage -Event 'offline') -TimeoutMs $httpTimeoutMs
        if ($offlineDelivery.Success) {
            _DLog ("Offline message sent via {0}." -f $offlineDelivery.Method)
        } else {
            _DLog 'Failed to send offline message.' -Level WARN
        }
    } else {
        _DLog 'Offline message skipped because it was already sent.' -Level DEBUG
    }
    _DLog 'Listener stopped.'
    }catch{$health.Loop='failed';throw}
    finally{
        Complete-EccDiscordQueueRemainders
        $SharedState['ListenerRunning']=$false
        if($health.Loop -notin @('failed','unconfigured')){$health.Loop='stopped'}
        Publish-EccDiscordPollHealth $health loop $health.Loop
    }
}

Export-ModuleMember -Function Start-DiscordListener, Send-WebhookMessage, Initialize-DiscordListener

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.DiscordListener' $script:eccImportClock $false}
