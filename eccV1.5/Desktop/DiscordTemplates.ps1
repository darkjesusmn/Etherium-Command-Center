# Render replies on the existing ServerManager worker. Never pass the raw
# profile, server output, or exception text into a Discord message.
function Write-DiscordAcknowledgement($request,$identity){
    try{
        if($identity.GameName -notmatch '\A[\p{L}\p{N} _.,()!''-]{1,96}\z'){$identity.GameName=$request.prefix}
        $who=if($request.requester -match '\A[\p{L}\p{N}_. -]{1,32}\z'){$request.requester}else{'A Discord player'}
        $verb=$request.kind.ToLowerInvariant()
        $event=if($verb -in 'players','info','version'){'received_command'}else{'received_'+$verb}
        $parts=@{event=$event}
        $text=New-DiscordGameMessage -Profile $identity -Prefix $request.prefix -Event $event -Values @{Requester=$who;Command=$verb} -DesktopParts $parts
        if($text -and $text.Length -le 2000){
            [Console]::WriteLine('PROGRESS-'+$replyPrefix+(ConvertTo-Json -InputObject @{ack=$text;parts=$parts} -Depth 4 -Compress))
        }
    }catch{$reply.discordWarning='ECC could not format the command acknowledgement.'}
}
function New-DesktopDiscordResponse($context,$snapshot){
    $key=$context.prefix
    $kind=$context.kind
    $context.template=$kind.ToLowerInvariant()
    $profile=$state.Profiles[$key]
    $name=[string]$profile.GameName
    if($name -notmatch '\A[\p{L}\p{N} _.,()!''-]{1,96}\z'){$name=$key}
    $public=@{Prefix=$key;GameName=$name;KnownGame=[string]$profile.KnownGame}
    $row=$snapshot.servers | Where-Object prefix -eq $key | Select-Object -First 1
    $values=@{}
    if(!$snapshot.ok -or !$context.confirmed){
        $context.template='error'
        if(!$context.reviewed){return "[ERROR] $key request unconfirmed. Review the saved profile and Discord permissions in ECC."}
        $event='command_error'
        $values.Command=$kind
        $values.Reason='Check server status in ECC before retrying.'
    }elseif($kind -eq 'Save'){
        $event='save_sent'
    }elseif($kind -eq 'Stop'){
        $event='stopped'
    }elseif($row.unknown){
        $context.template='error'
        return "[STATUS] $key process status is unconfirmed. Check Server Control in ECC."
    }elseif($row.launcherPending){
        $context.template='launcherPending'
        return "[STATUS] $key is offline. ECC is waiting for the launcher to exit before allowing another start."
    }elseif(!$row){
        $context.template='offlineStatus'
        # An absent registration does not establish that an external process
        # is offline. The legacy offline templates would overstate that fact.
        return "[STATUS] $key has no running process managed by this ECC desktop."
    }elseif($kind -in 'Info','Version'){
        return $context.detail
    }elseif($kind -eq 'Start'){
        $event='starting'
    }elseif($kind -eq 'Restart'){
        $event='restarted'
    }elseif($kind -eq 'Players'){
        if($null -eq $row.players){$context.template='unknownPlayers';return "[PLAYERS] $name has no recent player count. Refresh Players in ECC."}
        if($row.rosterComplete -eq $false){$context.template='unknownPlayers';return "[PLAYERS] $name reported $($row.players) connections. Current occupancy is unverified."}
        if(!$row.players){$event='players_none'}
        else{
            $event='players_list'
            $values.Names="$($row.players) connected"
            $roster=$state.RunningServers[$key].DesktopRoster
            if($roster.Names.Count -eq $row.players -and $row.players -le 20){
                $values.Names=$roster.Names -join ', '
            }
        }
    }else{
        $event='status_online'
        $values.Pid=[int]$row.pid
        $elapsed=[datetimeoffset]::UtcNow-[datetimeoffset]::FromUnixTimeMilliseconds($row.started)
        $values.Uptime=('{0}d {1:00}:{2:00}:{3:00}' -f $elapsed.Days,$elapsed.Hours,$elapsed.Minutes,$elapsed.Seconds)
        if($row.rosterComplete -eq $false){$values.StatusDetail="Reported connections: $($row.players). Current occupancy is unverified."}
        elseif($null -ne $row.players){$values.StatusDetail="Players: $($row.players)."}
    }
    $context.parts=@{event=$event}
    $text=New-DiscordGameMessage -Profile $public -Prefix $key -Event $event -Values $values -DesktopParts $context.parts
    if([string]::IsNullOrWhiteSpace($text) -or $text.Length -gt 2000){throw 'Discord template unavailable.'}
    $text
}

function Complete-DesktopDiscordResponse($context,$snapshot){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if(!$context.kind -or $context.prefix -cnotmatch '\A[A-Z0-9_-]{1,32}\z' -or
       $context.kind -cnotin 'Start','Stop','Restart','Status','Players','Save','Info','Version'){return}
    try{
        $text=New-DesktopDiscordResponse $context $snapshot
        if($context.remote){$snapshot.discordText=$text;$snapshot.discordTemplate=$context.template;$snapshot.discordParts=$context.parts}
        elseif($context.revision -cmatch '\A[A-F0-9]{64}\z'){
            $snapshot.discordEvents+=@(@{
                prefix=$context.prefix;profileRevision=$context.revision;kind=$context.kind;template=$context.template;text=$text;parts=$context.parts
            })
        }
    }catch{
        # A rendering failure must never change a server operation's outcome.
        $eccFailed=$_
        $snapshot.discordWarning='ECC could not format the Discord response. Check server status before retrying.'
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Complete-DesktopDiscordResponse' $eccSpan $eccFailed}
    }
}

# Events stay on the serialized server packet. Only the host knows approved
# routes, revisions and credentials, and delivers through its bounded outbox.
function Add-DesktopDiscordNotice($key,$entry,$kind,$message,$packet=$reply){
    if($entry.DesktopRevision -cnotmatch '\A[A-F0-9]{64}\z' -or $key -cnotmatch '\A[A-Z0-9_-]{1,32}\z'){return}
    $packet.discordEvents+=@(@{
        prefix=$key;profileRevision=$entry.DesktopRevision;kind=$kind;text="[$key] $message"
    })
}

function Test-DesktopReadyLine($game,[string]$line){
    if($line.Length -gt 8192 -or $line -match '<[^>]+>|\bchat\b'){return $false}
    switch($game){
        Minecraft {return $line -match '^(?:\[[^\]]+\]\s*:?\s*)*Done \([0-9.]+s\)! For help, type'}
        ProjectZomboid {return $line -match '\*\*\* SERVER STARTED \*\*\*\s*$'}
        Valheim {return $line -match '\bGame server connected\s*$'}
        SPT {return $line -match '\bServer has started, happy playing[!. ]*$'}
        7DaysToDie {return $line -match '\bINF StartGame done\b'}
        Satisfactory {return ($line -match 'Server startup time elapsed and saving/level loading is done.*WorldTimeSeconds\s*=\s*([0-9]+(?:\.[0-9]+)?)' -and [double]$Matches[1] -lt 45)}
    }
    return $false
}

function Update-DesktopDiscordReadiness($packet,[datetime]$now=[datetime]::UtcNow){
    foreach($row in $packet.servers){
        if(!$row.online -or $row.unknown -or $row.launcherPending -or $row.shutdown){continue}
        $key=$row.prefix
        $entry=$state.RunningServers[$key]
        if(!$entry.DesktopReadyDeadline -or $entry.DesktopReadyReported -or $row.pid -ne $entry.Pid){continue}
        if($null -ne $row.started -and $row.started -ne ([DateTimeOffset]$entry.StartTime).ToUnixTimeMilliseconds()){continue}
        if($entry.DesktopGameIdentity -and $row.gameIdentity -cne $entry.DesktopGameIdentity){continue}
        if($now -ge $entry.DesktopReadyDeadline){
            $entry.DesktopReadyReported=$true
            $row.starting=$false
            $row.readyExpired=$true
            $row.joinable=$false
            Add-DesktopDiscordNotice $key $entry 'ReadyTimeout' 'Startup readiness timed out. Check ECC before connecting.' $packet
            continue
        }
        $game=$state.Profiles[$key].KnownGame
        # Only confirmed, fresh adapter responses qualify. Observed joins,
        # a running PID and historical log batches cannot establish readiness.
        $ready=if($game -eq 'Hytale'){$row.login.state -eq 'Succeeded' -and $row.login.joinable -eq $true}
            elseif($game -eq 'Palworld'){
                $roster=$entry.DesktopRoster
                $roster -is [hashtable] -and $roster.ContainsKey('Count') -and $roster.Count -is [int] -and $roster.Count -ge 0 -and
                    $roster.Observed -is [datetime] -and $roster.Observed -ge $entry.StartTime -and
                    $roster.Observed -le $now -and $roster.Observed -gt $now.AddSeconds(-30) -and $roster.Until -is [datetime] -and $roster.Until -gt $now -and
                    (!$entry.DesktopGameIdentity -or $roster.gameIdentity -ceq $entry.DesktopGameIdentity) -and
                    (!$entry.DesktopActivityAt -or $entry.DesktopActivityAt -lt $roster.Observed) -and $row.rosterComplete -eq $true
            }
            else{$entry.DesktopReadyEvidence}
        if(!$ready){continue}
        $entry.DesktopReadyConfirmed=$true
        $entry.DesktopReadyReported=$true
        $row.starting=$false
        $row.joinable=$true
        Add-DesktopDiscordNotice $key $entry 'Joinable' '[JOINABLE] Server is ready to join.' $packet
    }
}

function Invoke-DesktopDiscordQuery($key,$kind){
    $p=$state.Profiles[$key]
    $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
    if(!$owner -or !$state.RunningServers[$key]){Refuse 'A managed server is required.'}
    $def=$p.Commands[$kind.ToLowerInvariant()]
    # Never pass through command text, endpoint, arguments or a raw reply.
    if($kind -ceq 'Info' -and $p.KnownGame -ceq 'Palworld' -and $def.Type -ceq 'Rest' -and
       $def.Method -ceq 'GET' -and $def.Endpoint -cin '/v1/api/info','/v1/api/server/info'){
        Assert-DesktopListener $owner $p Rest 8212
        $port=if($p.RestPort){[int]$p.RestPort}else{8212}
        $address=if($p.RestHost -eq '::1'){'[::1]'}else{'127.0.0.1'}
        $result=& $manager {param($address,$port,$p)
            Invoke-PalworldRestRequest -RestHost $address -Port $port -Password $p.RestPassword -Profile $p -Method GET -Endpoint '/v1/api/info' -ReturnMeta -DesktopLocal
        } $address $port $p
        if($result.Success -and $result.Parsed.servername){
            $version=[string]$result.Parsed.version
            if($version -cmatch '\Av?[0-9.]{1,32}\z'){return "[INFO] $key Palworld version $version"}
            return "[INFO] $key Palworld server responded."
        }
    }elseif($kind -ceq 'Version' -and $p.KnownGame -ceq '7DaysToDie' -and $def.Type -ceq 'Telnet' -and $def.Command -ceq 'version'){
        Assert-DesktopListener $owner $p Telnet 0
        if(!$p.TelnetPassword -or $p.TelnetPassword -match '[\p{Cc}]'){Refuse 'Check Telnet credentials.'}
        $address=if($p.TelnetHost -eq '::1'){'::1'}else{'127.0.0.1'}
        $result=& $manager {param($address,$p)
            Invoke-TelnetCommand -Address $address -Port $p.TelnetPort -Password $p.TelnetPassword -TimeoutMs 3000 -RequireLogin -Command version
        } $address $p
        if($result.Success -and $result.Response -match '(?im)^\s*(?:Game )?Version\s*[:=]\s*((?:Alpha |V)?[0-9.]{1,24}(?:\s*\(b[0-9]+\))?)'){
            return "[VERSION] $key $($Matches[1])"
        }
    }
    Refuse 'The approved profile query was unavailable or unconfirmed.'
}
