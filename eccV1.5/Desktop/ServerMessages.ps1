# Invoked by ServerBridge's single-threaded worker after matching prefix, PID
# and creation time. Only the launch-time profile supplies transport details.
function Assert-DesktopListener($owner,$profile,[string]$route,[int]$defaultPort){
    $address=[string]$profile[$route+'Host']
    if($address -and $address -notin '127.0.0.1','localhost','::1'){Refuse 'A local command address is required.'}
    $port=$profile[$route+'Port']
    if($null -eq $port){$port=$defaultPort}
    if([string]$port -notmatch '^[0-9]{1,5}$' -or [int]$port -lt 1 -or [int]$port -gt 65535){Refuse 'Check the command port in Server Manager.'}
    $listeners=@(Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue)
    if(!$listeners.Count){Refuse 'Connection failed. The server command port is not listening yet. No input sent.'}
    $members=@($owner.Snapshot())
    foreach($listener in $listeners){
        if($listener.OwningProcess -notin $members.Pid){Refuse 'The command port belongs to another process. No input sent.'}
    }
}

function Send-DesktopServerMessage($key,$request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $timer=[Diagnostics.Stopwatch]::StartNew()
    if($request.mode -notin 'chat','command' -or $request.text -isnot [string] -or
       [string]::IsNullOrWhiteSpace($request.text) -or $request.text.Length -gt 2048 -or
       $request.text -match '[\p{Cc}\u2028\u2029]'){Refuse 'Enter one non-empty line of up to 2048 characters.'}
    $profile=$state.Profiles[$key]
    $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
    if(!$profile -or !$owner){Refuse 'The server is no longer managed by this session.'}
    if($profile.EccDesktop.protocol -eq 'Disabled'){Refuse 'Server commands are disabled in this profile.'}
    $game=& $manager {param($p) _NormalizeGameIdentity (_GetProfileKnownGame $p)} $profile
    $choice=$request.route
    if($null -ne $choice -and ($choice -isnot [string] -or $choice -cnotin 'Auto','API','REST')){
        Refuse 'Choose Auto, API or REST.'
    }
    if($choice -in 'API','REST'){
        $expected=@{API='HTTPS API';REST='REST'}[$choice]
        if($request.mode -ne 'command' -or $game -ne @{API='satisfactory';REST='palworld'}[$choice] -or
           $profile.EccDesktop.protocol -ne $expected){
            Refuse 'That override requires the matching game and saved connection.'
        }
    }
    $command=$request.text.Trim()
    if($request.mode -eq 'chat'){
        $plain=$command.Replace('"',"'")
        $command=switch($game){
            minecraft {"say $command"}
            hytale {"/say $command"}
            projectzomboid {'servermsg "'+$plain+'"'}
            '7daystodie' {'say "'+$plain+'"'}
            palworld {"broadcast $plain"}
            default {
                if($profile.ChatCommand -notmatch '^[/.a-z0-9_-]+ +"\{message\}"$|^[/.a-z0-9_-]+ +\{message\}$'){
                    Refuse 'No server chat command is defined for this game. Use Command for supported console commands.'
                }
                $profile.ChatCommand.Replace('{message}',$plain)
            }
        }
    }
    # The classic command parser accepts user-specified URLs and transport
    # overrides. Live Logs accepts game syntax, never an alternate destination.
    $normalized=$command.TrimStart('/').TrimStart()
    if($normalized -match '^(?:(?:rest|api)\s*[:\s]|(?:get|post)\s+|https?://)'){
        Refuse 'Use a game command instead of an HTTP request or transport override.'
    }
    $copy=$profile.Clone()
    # If an owned stream disappears, do not let the legacy adapter replay
    # keystrokes into a window selected by process name.
    $copy.ProcessName=''
    $copy.StdinWindowProcessName=''
    $copy.StdinPreferWindow=$false
    $options=@{DesktopLocal=$true}
    if($request.mode -eq 'command' -and $request.verbose -is [bool] -and $request.verbose){$options.VerboseDebug=$true}
    $route='STDIN'
    if($game -eq 'palworld'){
        $route='REST'
        # The classic argument splitter can unwrap a one-word alias into a
        # scalar. Expand those aliases before invoking its REST parser.
        $alias=@{
            save='POST /v1/api/save';info='GET /v1/api/info';status='GET /v1/api/info'
            showplayers='GET /v1/api/players';players='GET /v1/api/players'
            metrics='GET /v1/api/metrics';settings='GET /v1/api/settings'
            stop='POST /v1/api/stop';doexit='POST /v1/api/stop'
        }
        if($request.mode -eq 'chat'){
            $command='POST /v1/api/announce '+(@{message=$request.text.Trim()}|ConvertTo-Json -Compress)
        }elseif($alias.ContainsKey($normalized)){$command=$alias[$normalized]}
        elseif($normalized -eq 'shutdown'){$command='shutdown 30'}
        elseif($normalized -notmatch '^(broadcast|shutdown|kickplayer|banplayer|unbanplayer)\s+\S'){
            Refuse 'Use a Palworld server command such as /Info, /ShowPlayers or /Broadcast followed by text.'
        }
        Assert-DesktopListener $owner $profile Rest 8212
        $options.ForceRest=$true
    }elseif($game -eq 'satisfactory'){
        $route='API'
        Assert-DesktopListener $owner $profile SatisfactoryApi 7777
        # Leave ECC's built-in console aliases intact. Explicit API function
        # names are routed to the same verified local listener.
        if($normalized -notmatch '^(?:save|(?:server\.)?savegame|players|status|querystate|(?:server\.)?queryserverstate|stop|quit|exit|(?:server\.)?shutdown)(?:\s|$)'){
            $command=$normalized
            $options.ForceSatisfactoryApi=$true
        }
    }elseif(![string]::IsNullOrWhiteSpace($profile.TelnetPassword)){
        $route='TELNET'
        Assert-DesktopListener $owner $profile Telnet 8081
    }elseif($game -ne 'minecraft' -and ![string]::IsNullOrWhiteSpace($profile.RconPassword)){
        $route='RCON'
        Assert-DesktopListener $owner $profile Rcon 25575
    }else{
        $handle=$state.StdinHandles[$key]
        if(!$handle -or ![object]::ReferenceEquals($handle,$owner.StandardInput)){
            Refuse 'No owned console input is available. Check the command connection in Server Manager.'
        }
    }
    if($route -ne 'STDIN'){
        $field=if($route -eq 'API'){'SatisfactoryApi'}else{$route}
        if($copy[$field+'Host'] -eq 'localhost'){$copy[$field+'Host']='127.0.0.1'}
        if($route -in 'API','REST' -and $copy[$field+'Host'] -eq '::1'){$copy[$field+'Host']='[::1]'}
        if($route -eq 'TELNET' -and $copy.TelnetPassword -match '[\p{Cc}]'){Refuse 'Invalid Telnet password format.'}
    }
    $state.Profiles[$key]=$copy
    try{
        $result=Invoke-ServerCommandText -Prefix $key -Command $command -SharedState $state @options
    }catch{Refuse "$route delivery uncertain. Check server output before retrying."}
    finally{$state.Profiles[$key]=$profile}
    if(!$result -or $result.Success -isnot [bool]){Refuse "$route result missing. Check server output before retrying."}
    if(!$result.Success){
        switch($result.FailureKind){
            'timeout' {Refuse "$route timed out. Delivery uncertain. Check server output before retrying."}
            'rejected' {Refuse "$route request rejected. Check credentials and command permissions."}
            'connection' {Refuse "$route connection failed. Check the server listener and port."}
            'missing' {Refuse "$route result missing or incomplete. Check server output before retrying."}
        }
        if($route -eq 'STDIN'){Refuse 'Console write failed. Check that the server still accepts input before retrying.'}
        Refuse "$route delivery was not confirmed. Check the server output, credentials and port before retrying."
    }
    if($request.mode -eq 'command'){Set-DesktopConsoleStopIntent $key $normalized $profile}
    $message=Protect-DesktopLine ([string]$result.Message) $profile
    if($message.Length -gt 4096){$message=$message.Substring(0,4096)+'...'}
    # Adapter debug lines may contain the command, login or URL. Only forward safe timing fields.
    $detail=''
    if($options.VerboseDebug){
        $detail="Owned server checked. $route adapter returned in $($timer.ElapsedMilliseconds) ms."
        foreach($line in $result.Debug){
            if($line -match '^duration_ms: (\d{1,10})$'){$detail+=" Transport duration $($Matches[1]) ms.";break}
        }
    }
    return @{route=$route;reply=$message;outcome='adapter_returned';elapsedMs=$timer.ElapsedMilliseconds;detail=$detail}

    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Send-DesktopServerMessage' $eccSpan $eccFailed}
    }
}
