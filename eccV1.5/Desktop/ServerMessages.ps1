# Invoked by ServerBridge's single-threaded worker after matching prefix, PID
# and creation time. Only the launch-time profile supplies transport details.
function New-DesktopMessageTarget($key){
    $entry=$state.RunningServers[$key]
    $profile=$state.Profiles[$key]
    $job=$state.PriorityLaunchJobs[$key+':Server']
    $game=@($entry.DesktopRoleView.Games)
    if(!$entry -or !$profile -or $profile.Prefix -ne $key -or !$job.Owner -or !$job.Owner.Generation -or
       $game.Count -ne 1 -or !$game[0].Pid -or !$game[0].StartedUtc){
        Refuse 'Verify the managed game process before sending a command.'
    }
    return @{Key=$key;Entry=$entry;Profile=$profile;Binding=$job;Owner=$job.Owner;Generation=$job.Owner.Generation
        Revision=$entry.DesktopRevision;Protocol=$profile.EccDesktop.protocol;Game=$profile.KnownGame
        Pid=$game[0].Pid;Birth=$game[0].StartedUtc;Identity="$($game[0].Pid):$($game[0].StartedUtc)"}
}
function Assert-DesktopMessageTarget($pin,[switch]$After){
    $key=$pin.Key
    $entry=$pin.Entry
    $owner=$pin.Owner
    $reason=if($After){'The server changed during delivery. The reply was discarded. Check server output before retrying.'}
        else{'The verified game or connection changed. Refresh Server Control before sending.'}
    try{
        $members=@($owner.Snapshot())
        $stamp=($members|ForEach-Object {"$($_.Pid):$($_.StartedUtc)"}) -join ','
        $verified=$owner.VerifyMember($pin.Pid,$pin.Birth)
    }catch{Refuse $reason}
    $view=$entry.DesktopRoleView
    $job=$state.PriorityLaunchJobs[$key+':Server']
    if($verified -ne $true -or $owner.IsDisposed -or $owner.Generation -cne $pin.Generation -or
       ![object]::ReferenceEquals($pin.Binding,$job) -or ![object]::ReferenceEquals($job.Owner,$owner) -or
       ![object]::ReferenceEquals($job.RuntimeEntry,$entry) -or ![object]::ReferenceEquals($entry,$state.RunningServers[$key]) -or
       ![object]::ReferenceEquals($state.Profiles[$key],$pin.Profile) -or $pin.Profile.Prefix -ne $key -or
       $pin.Profile.KnownGame -cne $pin.Game -or $pin.Profile.EccDesktop.protocol -cne $pin.Protocol -or
       $entry.DesktopRevision -cne $pin.Revision -or $entry.DesktopGameIdentity -cne $pin.Identity -or
       $view.Generation -cne $pin.Generation -or $view.Stamp -cne $stamp -or @($view.Games).Count -ne 1 -or
       $view.Games[0].Pid -ne $pin.Pid -or $view.Games[0].StartedUtc -ne $pin.Birth -or
       ($pin.Handle -and (![object]::ReferenceEquals($pin.Handle,$state.StdinHandles[$key]) -or
            ![object]::ReferenceEquals($pin.Handle,$owner.StandardInput)))){Refuse $reason}
    foreach($field in $pin.Connection.Keys){
        if(![object]::Equals($pin.Connection[$field],$pin.Profile[$field])){Refuse $reason}
    }
}

function Assert-DesktopListener($owner,$profile,[string]$route,[int]$defaultPort){
    $address=[string]$profile[$route+'Host']
    if($address -and $address -notin '127.0.0.1','localhost','::1'){Refuse 'A local command address is required.'}
    $port=$profile[$route+'Port']
    if($null -eq $port){$port=$defaultPort}
    if([string]$port -notmatch '^[0-9]{1,5}$' -or [int]$port -lt 1 -or [int]$port -gt 65535){Refuse 'Check the command port in Server Manager.'}
    $pin=New-DesktopMessageTarget $profile.Prefix
    if(![object]::ReferenceEquals($pin.Owner,$owner) -or $pin.Profile[$route+'Host'] -ne $profile[$route+'Host'] -or
        $pin.Profile[$route+'Port'] -ne $profile[$route+'Port']){Refuse 'Refresh the launch connection before sending.'}
    $pin.Connection=@{}
    foreach($field in ($route+'Host'),($route+'Port')){$pin.Connection[$field]=$profile[$field]}
    $listeners=@(Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue)
    if(!$listeners.Count){Refuse 'Connection failed. The server command port is not listening yet. No input sent.'}
    $local=$false
    foreach($listener in $listeners){
        if($listener.OwningProcess -ne $pin.Pid){Refuse 'The command port belongs to another process. No input sent.'}
        if($address -eq '::1'){$local=$local -or $listener.LocalAddress -in '::1','::'}
        else{$local=$local -or $listener.LocalAddress -in '127.0.0.1','0.0.0.0','::'}
    }
    if(!$local){Refuse 'The command port is not listening on the selected local interface. No input sent.'}
    Assert-DesktopMessageTarget $pin
}

function Send-DesktopServerMessage($key,$request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $timer=[Diagnostics.Stopwatch]::StartNew()
    if($request.mode -isnot [string] -or $request.mode -notin 'chat','command' -or $request.text -isnot [string] -or
       [string]::IsNullOrWhiteSpace($request.text) -or $request.text.Length -gt 2048 -or
       $request.text -match '[\p{Cc}\u2028\u2029]'){Refuse 'Enter one non-empty line of up to 2048 characters.'}
    $pin=New-DesktopMessageTarget $key
    $profile=$pin.Profile
    $owner=$pin.Owner
    if(($null -ne $request.prefix -and $request.prefix -ne $key) -or
       ($null -ne $request.gameIdentity -and $request.gameIdentity -cne $pin.Identity)){
        Refuse 'The requested game changed. Refresh Server Control before sending.'
    }
    Assert-DesktopMessageTarget $pin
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
    if((& $manager {param($text) Test-EccBackupCommand $text} $normalized)){Refuse 'ECC does not request server backups.'}
    # A chat template comes from the saved profile. Its message is never an
    # operator-selected save name, including player notices sent by maintenance.
    if($request.mode -eq 'chat' -and $game -eq 'satisfactory' -and
       (& $manager {param($text) Test-EccSatisfactorySaveCommand -Command $text} $normalized)){
        Refuse 'The configured chat command requests a save. Review the chat command before sending.'
    }
    $copy=$profile.Clone()
    # If an owned stream disappears, do not let the legacy adapter replay
    # keystrokes into a window selected by process name.
    $copy.ProcessName=''
    $copy.StdinWindowProcessName=''
    $copy.StdinPreferWindow=$false
    $copy.EccDesktop=@{protocol=$pin.Protocol}
    $options=@{DesktopLocal=$true;DesktopProfile=$copy}
    if($request.mode -eq 'command' -and $request.verbose -is [bool] -and $request.verbose){$options.VerboseDebug=$true}
    $route='STDIN'
    $protocol=$pin.Protocol
    if($null -ne $protocol -and ($protocol -isnot [string] -or $protocol -notin '','Console','Telnet','RCON','REST','HTTPS API')){
        Refuse 'Review the command connection saved for this launch.'
    }
    if(($protocol -and $game -eq 'palworld' -and $protocol -ne 'REST') -or
       ($protocol -and $game -eq 'satisfactory' -and $protocol -ne 'HTTPS API') -or
       ($protocol -eq 'REST' -and $game -ne 'palworld') -or ($protocol -eq 'HTTPS API' -and $game -ne 'satisfactory')){
        Refuse 'The saved command connection does not match this game. Review it in Server Manager.'
    }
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
        $field='Rest';$defaultPort=8212
        $options.ForceRest=$true
    }elseif($game -eq 'satisfactory'){
        $route='API'
        $field='SatisfactoryApi';$defaultPort=7777
        # Leave ECC's built-in console aliases intact. Explicit API function
        # names are routed to the same verified local listener.
        if($normalized -notmatch '^(?:save|(?:server\.)?savegame|players|status|querystate|(?:server\.)?queryserverstate|stop|quit|exit|(?:server\.)?shutdown)(?:\s|$)'){
            $command=$normalized
            $options.ForceSatisfactoryApi=$true
        }
    }elseif(!$protocol -and $profile.TelnetPassword -and $profile.RconPassword){
        Refuse 'Choose a single command connection in Server Manager.'
    }elseif($protocol -eq 'Telnet' -or (!$protocol -and $profile.TelnetPassword)){
        $route='TELNET'
        $field='Telnet';$defaultPort=8081
    }elseif($protocol -eq 'RCON' -or (!$protocol -and $game -ne 'minecraft' -and $profile.RconPassword)){
        if($profile.EditionId -eq 'bed' -or $profile.Executable -match '(^|[\\/])bedrock_server\.exe$'){Refuse 'Bedrock does not support RCON. Review the command connection.'}
        $route='RCON'
        $field='Rcon';$defaultPort=25575
    }else{
        $handle=$state.StdinHandles[$key]
        if(!$handle -or ![object]::ReferenceEquals($handle,$owner.StandardInput)){
            Refuse 'No owned console input is available. Check the command connection in Server Manager.'
        }
        $pin.Handle=$handle
    }
    if($route -ne 'TELNET'){$copy.TelnetPassword=''}
    if($route -ne 'RCON'){$copy.RconPassword=''}
    $pin.Connection=@{}
    foreach($name in 'TelnetPassword','RconPassword','RestPassword','AdminPassword','RestProtocol','SatisfactoryApiToken','ChatCommand','EditionId'){
        $pin.Connection[$name]=$profile[$name]
    }
    if($route -ne 'STDIN'){
        if($route -in 'TELNET','RCON'){
            $password=$copy[$field+'Password']
            if($password -isnot [string] -or [string]::IsNullOrWhiteSpace($password) -or $password -match '[\p{Cc}]'){
                Refuse "Check the $route password in Server Manager."
            }
        }
        foreach($name in ($field+'Host'),($field+'Port')){$pin.Connection[$name]=$profile[$name]}
        if(!$copy[$field+'Host'] -or $copy[$field+'Host'] -eq 'localhost'){$copy[$field+'Host']='127.0.0.1'}
        if($route -in 'API','REST' -and $copy[$field+'Host'] -eq '::1'){$copy[$field+'Host']='[::1]'}
        Assert-DesktopListener $owner $profile $field $defaultPort
    }
    # Keep the transport copy private. A late callback can replace a launch
    # in the shared map. Never publish the copy or restore a stale profile.
    $checkTarget=${function:Assert-DesktopMessageTarget}
    $checkListener=${function:Assert-DesktopListener}
    $options.DesktopGuard={
        if($route -ne 'STDIN'){& $checkListener $pin.Owner $pin.Profile $field $defaultPort}
        & $checkTarget $pin
    }.GetNewClosure()
    Assert-DesktopMessageTarget $pin
    try{
        $result=Invoke-ServerCommandText -Prefix $key -Command $command -SharedState $state @options
    }catch{Refuse "$route delivery uncertain. Check server output before retrying."}
    Assert-DesktopMessageTarget $pin -After
    if($result -isnot [Collections.IDictionary] -or $result.Success -isnot [bool]){Refuse "$route result missing. Check server output before retrying."}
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

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Send-DesktopServerMessage' $eccSpan $eccFailed}
    }
}
