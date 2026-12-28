[CmdletBinding()]
param([string]$Root)
# The host owns the bot session. Secrets arrive only over the worker's stdin pipe.
# Do not invoke the legacy listener loop here: its automatic notices, dispatch and
# logging run outside desktop review, process ownership and redaction controls.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$ProgressPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
$modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
$discordModule=Import-Module (Join-Path $modules 'DiscordListener.psm1') -DisableNameChecking -PassThru
$discordState=@{Settings=@{};Profiles=@{}}
Initialize-DiscordListener $discordState
. (Join-Path $PSScriptRoot 'DiscordRules.ps1')
$session=$null

function Discord-Failure([hashtable]$outcome){
    $status=[int]$outcome.statusCode
    $delay=5000
    $message=switch($status){
        401 {'Discord rejected the bot token. Review Bot Settings.'}
        403 {'Discord denied access. Check View Channel, Read Message History, Send Messages, Embed Links and Attach Files permissions.'}
        404 {'Discord could not find the selected channel. Check the channel ID.'}
        413 {'Discord rejected the upload size. Choose smaller files.'}
        429 {
            $delay=30000
            if($outcome.retryAfter -gt 0){$delay=[long][math]::Ceiling(1000*[double]$outcome.retryAfter)}
            'Discord requested a pause. Wait before retrying.'
        }
        default {
            if($outcome.outcome -eq 'timeout'){'Discord timed out. Check chat before retrying a send.'}
            elseif($outcome.outcome -eq 'parse_failure'){'Discord returned an unreadable response. Check chat before retrying.'}
            else{'Discord did not confirm the request. Check connectivity and channel settings.'}
        }
    }
    @{ok=$false;error=$message;statusCode=$status;retryAfterMs=$delay}
}

function Get-DesktopDiscordMedia([string]$source){
    if(!$source){return ''}
    if($source -ceq 'patch'){return 'attachment://patchy.png'}
    $url=$null
    if($source.Length -gt 2048 -or ![uri]::TryCreate($source,[UriKind]::Absolute,[ref]$url) -or
       $url.Scheme -ne 'https' -or !$url.Host -or $url.UserInfo){throw 'Invalid embed media'}
    # Forward the URL to Discord only. ECC never downloads untrusted media.
    $url.AbsoluteUri
}

function ConvertTo-DesktopDiscordEmbed($embed,$uploads,$files){
    $rich=@{}
    $chars=0
    foreach($key in 'title','description','footer'){
        $value=([string]$embed.$key).Trim()
        if(!$value){continue}
        if($value.Length -gt @{title=256;description=4096;footer=2048}[$key]){throw 'Embed length'}
        $chars+=$value.Length
        if($key -eq 'footer'){$rich.footer=@{text=$value}}else{$rich[$key]=$value}
    }
    if($embed.fields.Count -gt 25){throw 'Embed field count'}
    if($embed.fields){
        $rich.fields=@(foreach($field in $embed.fields){
            $name=([string]$field.name).Trim()
            $value=([string]$field.value).Trim()
            if(!$name -or !$value -or $name.Length -gt 256 -or $value.Length -gt 1024){throw 'Embed field'}
            $chars+=$name.Length+$value.Length
            @{name=$name;value=$value;inline=($field.inline -is [bool] -and $field.inline)}
        })
    }
    foreach($key in 'thumbnail','image'){
        if($embed.$key -ceq 'upload'){
            $encoded=$uploads.$key
            if($encoded -isnot [string] -or $encoded.Length -gt 2796204){throw 'Invalid image size'}
            if($key -eq 'image' -and $embed.thumbnail -ceq 'upload' -and [string]::Equals($encoded,$uploads.thumbnail)){
                $url=$rich.thumbnail.url
            }else{
                $bytes=[Convert]::FromBase64String($encoded)
                if($bytes.Length -lt 24 -or $bytes.Length -gt 2097152){throw 'Invalid image size'}
                if([BitConverter]::ToString($bytes,0,8) -ceq '89-50-4E-47-0D-0A-1A-0A'){$extension='png'}
                elseif([BitConverter]::ToString($bytes,0,3) -ceq 'FF-D8-FF'){$extension='jpg'}
                else{throw 'Invalid image type'}
                $filename="$key.$extension"
                $files.Add(@{filename=$filename;bytes=$bytes})
                $url="attachment://$filename"
            }
        }else{
            if($null -ne $uploads.$key){throw 'Unexpected upload'}
            $url=Get-DesktopDiscordMedia $embed.$key
        }
        if($url){$rich[$key]=@{url=$url}}
    }
    if(!$rich.Count -or $chars -gt 6000){throw 'Invalid embed'}
    if($embed.color){
        if($embed.color -notmatch '\A#[a-f0-9]{6}\z'){throw 'Invalid embed color'}
        $rich.color=[Convert]::ToInt32($embed.color.Substring(1),16)
    }
    $rich
}

function ConvertFrom-DesktopDiscordEmbed($embed,$connection){
    if(!$embed){return}
    $model=@{image='';thumbnail='';color='';fields=@()}
    foreach($key in 'title','description','footer'){
        $value=if($key -eq 'footer'){$embed.footer.text}else{$embed.$key}
        $model[$key]=([string]$value).Replace($connection.token,'[redacted]')
    }
    if($null -ne $embed.color -and $embed.color -ge 0 -and $embed.color -le 16777215){
        $model.color='#{0:X6}' -f [int]$embed.color
    }
    foreach($key in 'image','thumbnail'){
        $url=[string]$embed.$key.url
        if($url -eq 'attachment://patchy.png'){$model[$key]='patch'}
        elseif($url.StartsWith('https://') -and !$url.Contains($connection.token)){$model[$key]=$url}
    }
    $model.fields=@(foreach($field in $embed.fields){
        @{
            name=([string]$field.name).Replace($connection.token,'[redacted]')
            value=([string]$field.value).Replace($connection.token,'[redacted]')
            inline=[bool]$field.inline
        }
    })
    $model
}

function Convert-DesktopDiscordMessage($msg,$connection,[bool]$history){
    if([string]$msg.id -notmatch '\A[0-9]{1,20}\z' -or [string]$msg.author.id -notmatch '\A[0-9]{1,20}\z' -or
       [string]$msg.channel_id -cne $connection.channelId){throw 'Invalid Discord message identity.'}
    $stamp=[DateTimeOffset]::Parse([string]$msg.timestamp,[Globalization.CultureInfo]::InvariantCulture)
    $own=[string]$msg.author.id -ceq $connection.botId
    $name=[string]$msg.author.username
    $text=[string]$msg.content
    $roles=$null
    if($msg.member.roles -is [array]){
        $roles=@($msg.member.roles | Where-Object {$_ -is [string] -and $_ -match '\A[0-9]{1,20}\z'})
    }
    $result=@{
        id=[string]$msg.id;channelId=$connection.channelId;authorId=[string]$msg.author.id
        author=$name.Replace($connection.token,'[redacted]');bot=($own -or [bool]$msg.author.bot)
        own=$own;text=$text.Replace($connection.token,'[redacted]');time=$stamp.ToUnixTimeMilliseconds()
        roles=$roles;webhook=[bool]$msg.webhook_id;history=$history;guildId=[string]$msg.guild_id
    }
    if($msg.embeds){$result.embed=ConvertFrom-DesktopDiscordEmbed $msg.embeds[0] $connection}
    $result
}

function Get-DesktopDiscordRoles($routeConnection,$row,$page){
    # REST history can omit member and guild. Derive the guild only from the
    # approved channel and never reuse a member grant across polling pages.
    $userId=$row.authorId
    if($row.channelId -cne $routeConnection.channelId -or $userId -cnotmatch '\A[0-9]{15,20}\z'){return}
    if($row.guildId -and $routeConnection.guild -and $row.guildId -cne $routeConnection.guild){return}
    if($page.members.ContainsKey($userId)){return $page.members[$userId]}
    if($session.rolesRetryAt -gt [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()){return}
    $page.members[$userId]=@()
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        foreach($part in 'channel','member'){
            if($part -eq 'channel' -and $routeConnection.guild){continue}
            if($part -eq 'channel'){
                if($page.checkedChannel){return}
                $page.checkedChannel=$true
            }
            $remaining=4000-$page.clock.ElapsedMilliseconds
            if($remaining -lt 100){return}
            $path=if($part -eq 'channel'){"/channels/$($routeConnection.channelId)"}else{"/guilds/$($routeConnection.guild)/members/$userId"}
            $outcome=@{}
            $json=& $discordModule {
                param($endpoint,$auth,$ms,$result)
                _DiscordRequest -Path $endpoint -Token $auth -TimeoutMs $ms -PollOutcome $result
            } $path $routeConnection.token ([Math]::Min(1500L,$remaining)) $outcome
            if($outcome.outcome -ne 'returned'){
                if($outcome.statusCode -ne 404){
                    $delay=if($outcome.statusCode -eq 429){[Math]::Max(30.0,[double]$outcome.retryAfter)}else{5}
                    $session.rolesRetryAt=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()+1000*$delay
                }
                return
            }
            $data=ConvertFrom-Json -InputObject $json
            if($part -eq 'channel'){
                if($data.id -isnot [string] -or $data.id -cne $routeConnection.channelId -or
                   $data.guild_id -isnot [string] -or $data.guild_id -cnotmatch '\A[0-9]{15,20}\z'){return}
                $routeConnection.guild=$data.guild_id
                if($row.guildId -and $row.guildId -cne $routeConnection.guild){return}
            }else{
                if($data.user.id -isnot [string] -or $data.user.id -cne $userId -or $data.roles -isnot [array]){return}
                $page.members[$userId]=@($data.roles | Where-Object {$_ -is [string] -and $_ -cmatch '\A[0-9]{15,20}\z'})
                $failed=$false
                return $page.members[$userId]
            }
        }
    }catch{return}
    finally{Complete-EccSpan 'Get-DesktopDiscordRoles' $clock $failed}
}

function Read-DiscordPage($connection,$settings,[bool]$history){
    $outcome=@{}
    $messages=@(& $discordModule {
        param($auth,$channel,$after,$outcome)
        _GetNewMessages -Token $auth -ChannelId $channel -AfterMessageId $after -TimeoutMs 10000 -Outcome $outcome
    } $connection.token $connection.channelId $connection.cursor $outcome)
    if($outcome.outcome -notin 'messages','empty'){return Discord-Failure $outcome}

    $batch=[Collections.Generic.List[object]]::new()
    $rules=[Collections.Generic.List[object]]::new()
    $cursor=$connection.cursor
    foreach($msg in ($messages | Sort-Object {[decimal]$_.id})){
        if([decimal]$msg.id -le [decimal]$cursor){continue}
        $row=Convert-DesktopDiscordMessage $msg $connection $history
        $cursor=$row.id
        if($row.own -and $connection.sent.Contains($row.id)){continue}
        $batch.Add($row)
    }
    # Claim the page before rule resolution. A malformed rule must never retry
    # a server action on the next poll. Bootstrap messages are display only.
    $connection.cursor=$cursor
    $connection.ready=$true
    if(!$history -and $settings){
        $discordState.Profiles=@{}
        foreach($key in $settings.prefixes){
            if($key -is [string] -and $key -cmatch '\A[A-Z0-9_-]{1,32}\z'){
                $discordState.Profiles[$key]=@{Prefix=$key}
            }
        }
        $rolePage=@{members=@{};clock=[Diagnostics.Stopwatch]::StartNew()}
        $lookup={Get-DesktopDiscordRoles $connection $row $rolePage}
        foreach($row in $batch){
            if($row.bot -or $row.own -or $row.webhook -or !$row.text){continue}
            $action=Resolve-DesktopDiscordMessage $row $settings $discordState.Profiles $connection.botId $session.ruleIndex $lookup
            if($null -ne $action){
                $action.channelId=$connection.channelId
                if($action.kind -eq 'command'){
                    $action.messageId=$row.id
                    $action.sentAt=$row.time
                    $action.authorId=$row.authorId
                }
                $rules.Add($action)
            }
        }
    }
    @{ok=$true;botId=$connection.botId;botName=$connection.botName;channelId=$connection.channelId;messages=$batch.ToArray();actions=$rules.ToArray()}
}

function Invoke-DesktopDiscordRequest($request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($request.action -eq 'Variants'){
        $events=@{
            online='online';offline='offline';start='starting';restart='restarted';stop='stopped';save='save_sent'
            status='status_online';error='command_error';players=@('players_none','players_list')
            received_start='received_start';received_restart='received_restart';received_stop='received_stop'
            received_save='received_save';received_status='received_status';received_players='received_command'
            received_version='received_command';received_info='received_command'
        }
        $key=[string]$request.key
        if(!$events.ContainsKey($key)){return @{ok=$false;error='No rotating lines for this event.'}}
        Import-Module (Join-Path $modules 'ServerManager.psm1') -Function New-DiscordSystemMessage,New-DiscordGameMessage -DisableNameChecking -ErrorAction Stop
        $sets=@()
        foreach($event in $events[$key]){
            $parts=@{Catalog=$true;event=$event}
            if($key -in 'online','offline'){$null=New-DiscordSystemMessage -Event $event -DesktopParts $parts}
            else{$null=New-DiscordGameMessage -Profile @{KnownGame=[string]$request.game;GameName='Example'} -Event $event -DesktopParts $parts}
            $sets+=$parts
        }
        return @{ok=$true;variants=$sets}
    }
    if($request.action -eq 'Disconnect'){
        $script:session=$null
        return @{ok=$true}
    }
    if($request.action -eq 'Connect'){
        $script:session=$null
        if($request.token -isnot [string] -or $request.token -notmatch '\A[A-Za-z0-9._-]{16,512}\z' -or
           $request.channelId -isnot [string] -or $request.channelId -notmatch '\A[0-9]{1,20}\z'){
            return @{ok=$false;error='Enter a bot token and numeric Discord channel ID.'}
        }
        $ids=@($request.channelId)
        foreach($id in $request.channelIds){
            if($id -isnot [string] -or $id -notmatch '\A[0-9]{1,20}\z'){return @{ok=$false;error='Invalid channel ID.'}}
            if($ids -cnotcontains $id){$ids+=$id}
        }
        $outcome=@{}
        $identity=& $discordModule {
            param($auth,$result)
            _DiscordRequest -Path '/users/@me' -Token $auth -TimeoutMs 10000 -PollOutcome $result
        } $request.token $outcome
        if($outcome.outcome -ne 'returned'){return Discord-Failure $outcome}
        $bot=ConvertFrom-Json -InputObject $identity
        if([string]$bot.id -notmatch '\A[0-9]{1,20}\z' -or $bot.bot -ne $true){
            return @{ok=$false;error='Discord did not confirm a bot account.'}
        }
        # The host rotates polls. Bootstrap each extra channel separately to
        # bound connect latency and prevent historical commands being replayed.
        $candidate=@{channelId=$request.channelId;routes=@{}}
        foreach($id in $ids){
            $candidate.routes[$id]=@{token=$request.token;channelId=$id;cursor='';ready=$false
                botId=[string]$bot.id;botName=([string]$bot.username).Replace($request.token,'[redacted]')
                sent=[Collections.Generic.Queue[string]]::new()}
        }
        $page=Read-DiscordPage $candidate.routes[$request.channelId] $null $true
        if($page.ok -and $request.validateAll -eq $true){
            foreach($id in $ids){
                if($id -eq $request.channelId){continue}
                $history=Read-DiscordPage $candidate.routes[$id] $null $true
                if(!$history.ok){return $history}
                $page.messages+=@($history.messages)
            }
        }
        if($page.ok){
            $script:session=$candidate
            # Render both Classic greetings once on the isolated worker. The
            # host sends them only on confirmed bot session transitions.
            if($request.shifts -eq $true){
                try{
                    Import-Module (Join-Path $modules 'ServerManager.psm1') -Function New-DiscordSystemMessage -DisableNameChecking -ErrorAction Stop
                    $on=@{event='online'};$off=@{event='offline'}
                    $page.shifts=@{online=(New-DiscordSystemMessage -Event online -DesktopParts $on);offline=(New-DiscordSystemMessage -Event offline -DesktopParts $off);on=$on;off=$off}
                }catch{$page.shifts=$null}
            }
        }
        return $page
    }
    if(!$session){return @{ok=$false;error='Connect the Discord bot before using chat.'}}
    $id=$request.channelId
    if($null -eq $id){$id=$session.channelId}
    if($id -isnot [string] -or !$session.routes.ContainsKey($id)){
        return @{ok=$false;error='That channel is not part of the connected Discord session.'}
    }
    $connection=$session.routes[$id]
    if($request.action -eq 'Poll'){
        if($request.settings){
            if($request.settings.channelId -cne $session.channelId -or !(Get-DesktopDiscordRoute $request.settings $id)){
                return @{ok=$false;error='Reconnect after changing Discord routing.'}
            }
            $index=New-DesktopDiscordRuleIndex $request.settings
            $session.settings=$request.settings
            $session.ruleIndex=$index
            $session.revision=$request.revision
        }elseif(!$request.revision -or $session.revision -cne $request.revision -or !(Get-DesktopDiscordRoute $session.settings $id)){
            return @{ok=$false;error='Reconnect after changing Discord routing.'}
        }
        return Read-DiscordPage $connection $session.settings (!$connection.ready)
    }
    if($request.action -eq 'Send'){
        $payload=@{allowed_mentions=@{parse=@()}}
        if(![string]::IsNullOrWhiteSpace($request.text)){
            if($request.text -isnot [string] -or $request.text.Length -gt 2000){return @{ok=$false;error='Enter up to 2000 characters.'}}
            $payload.content=$request.text
        }
        $attach=$false
        $files=[Collections.Generic.List[object]]::new()
        if($request.embed){
            try{$rich=ConvertTo-DesktopDiscordEmbed $request.embed $request.uploads $files}
            catch{return @{ok=$false;error='Check embed text lengths, fields, color and PNG or JPEG selections.'}}
            $payload.embeds=@($rich)
            $attach=$rich.image.url -eq 'attachment://patchy.png' -or $rich.thumbnail.url -eq 'attachment://patchy.png'
            if($attach){$payload.attachments=@(@{id=0;filename='patchy.png'})}
            foreach($file in $files){
                $payload.attachments+=@(@{id=$payload.attachments.Count;filename=$file.filename})
            }
        }elseif(!$payload.content){
            return @{ok=$false;error='Provide message text or an embed.'}
        }
        $body=ConvertTo-Json -InputObject $payload -Depth 6 -Compress
        if($body.Contains($connection.token)){
            return @{ok=$false;error='Bot credentials must not appear in messages.'}
        }
        $outcome=@{}
        $raw=& $discordModule {
            param($auth,$channel,$body,$result,$patch,$files)
            $extra=@{}
            if($files.Count){$extra.Uploads=$files.ToArray()}
            _DiscordRequest -Path "/channels/$channel/messages" -Method POST -Token $auth -Body $body -TimeoutMs 10000 -PollOutcome $result -AttachPatch:$patch @extra
        } $connection.token $connection.channelId $body $outcome $attach $files
        if($outcome.outcome -ne 'returned'){return Discord-Failure $outcome}
        $receipt=ConvertFrom-Json -InputObject $raw
        $row=Convert-DesktopDiscordMessage $receipt $connection $false
        if(!$row.own){return @{ok=$false;error='Discord did not confirm the sender. Check chat before retrying.'}}
        if($files.Count){
            foreach($key in 'thumbnail','image'){
                if($rich.$key.url -like 'attachment://*' -and (!$receipt.embeds -or !$receipt.embeds[0].$key.url)){
                    return @{ok=$false;error='Discord received the message but did not confirm the artwork. Check Discord and Embed Links permissions before retrying.'}
                }
            }
        }
        if($attach -and $row.embed){
            foreach($key in 'image','thumbnail'){
                if($request.embed.$key -eq 'patch'){$row.embed[$key]='patch'}
            }
        }
        $connection.sent.Enqueue($row.id)
        if($connection.sent.Count -gt 128){$null=$connection.sent.Dequeue()}
        return @{ok=$true;message=$row}
    }
    @{ok=$false;error='Unknown Discord request.'}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopDiscordRequest' $eccSpan $eccFailed}
    }
}

while($null -ne ($line=[Console]::ReadLine())){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    try{
        $request=ConvertFrom-Json -InputObject $line
        $result=Invoke-DesktopDiscordRequest $request
        $result.work=$script:eccWork
        $result.elapsedMs=$timer.ElapsedMilliseconds
        $json=ConvertTo-Json -InputObject $result -Depth 8 -Compress
    }catch{
        # No exception text, API responses, token or message content in diagnostics.
        $json=ConvertTo-Json -Depth 5 -Compress -InputObject @{ok=$false;error='Discord request failed. Check the channel before retrying.';retryAfterMs=5000;work=$script:eccWork}
    }finally{
        $line=$request=$result=$null
        $Error.Clear()
    }
    [Console]::WriteLine($json)
    $script:eccWork.Clear()
}
