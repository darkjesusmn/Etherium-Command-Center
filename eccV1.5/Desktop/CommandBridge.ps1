# Catalog requests run in an isolated file worker. Player queries run in the owned
# ServerManager session and consume only new output; never poll a process by name.
function Get-DesktopCommandCatalog($request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $tab=$request.tab
    $query=([string]$request.search).Trim()
    if($tab -notin 'Commands','Items','Vehicles','Modded' -or $query.Length -gt 128 -or
       $request.prefix -notmatch '^[a-z0-9_-]{1,32}$' -or [int]$request.offset -lt 0){Refuse 'Invalid catalog selection.'}
    $dir=LocalPath (Join-Path $Root Profiles)
    $p=$null
    foreach($file in [IO.DirectoryInfo]::new($dir).EnumerateFiles('*.json')){
        # Match ProfileBridge eligibility. Keep identity and revision failures outside this catch.
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){continue}
            $read=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$read.Text.TrimStart().StartsWith('{')){continue}
            $raw=ConvertFrom-Json -InputObject $read.Text
        }catch{continue}
        if($raw.Prefix -isnot [string] -or $raw.Prefix -ne $request.prefix){continue}
        if($p -or $read.Hash -cne $request.profileRevision){Refuse 'The profile changed. Reload before opening its commands.'}
        $p=ConvertTo-Hashtable $raw
        # PreparedCommands inspects the command definition's PSObject properties.
        foreach($field in 'Commands','ExtraCommands'){
            if($raw.$field){foreach($prop in $raw.$field.PSObject.Properties){$p[$field][$prop.Name]=$prop.Value}}
        }
    }
    if(!$p){Refuse 'The selected profile was not found.'}
    $game=& $manager {param($profile) _GetKnownGameFromProfile $profile} $p
    if($request.imageAction){return Invoke-DesktopImages $game $p $request}
    $app=Split-Path $PSScriptRoot
    $config=Join-Path $app Config
    $note=''
    $kind='Item'
    $details=$null
    $candidates=@()
    $source='Vanilla'
    if($tab -eq 'Commands'){
        Import-Module (Join-Path $modules Commands.psm1) -DisableNameChecking
        $path=LocalPath (Join-Path $Root 'Config\CommandCatalog.json')
        $fallbacks=@((LocalPath (Join-Path $config CommandCatalog.json)),(LocalPath (Join-Path $app 'Packaging\FirstRun\CommandCatalog.json')))
        $operation=[pscustomobject]@{}
        $operation|Add-Member ScriptMethod Report {}
        $operation|Add-Member ScriptMethod ThrowIfCancellationRequested {}
        $gameName=if($game){$game}else{$p.GameName}
        try{$items=Get-EccPreparedCommands -CatalogPath $path -FallbackCatalogPaths $fallbacks -Profile $p -GameName $gameName -Operation $operation}
        catch{
            if($_.Exception.Message -notlike 'No commands found*'){throw}
            $items=@()
        }
        $kind='Command'
    }else{
        if($game -eq 'ProjectZomboid'){Import-Module (Join-Path $modules PzModCatalog.psm1) -DisableNameChecking}
        if($tab -eq 'Modded'){
            if($game -ne 'ProjectZomboid'){Refuse 'Mod discovery is available for Project Zomboid.'}
            $p.FolderPath=LocalPath ([Environment]::ExpandEnvironmentVariables($p.FolderPath))
            $roots=@(foreach($rootDir in @($p.ConfigRoot)+@($p.ConfigRoots)){
                if($rootDir){LocalPath ([Environment]::ExpandEnvironmentVariables($rootDir))}
            })
            if(!$roots.Count){$roots=@(LocalPath (Join-Path $env:USERPROFILE 'Zomboid\Server'))}
            $p.ConfigRoot=$roots[0];$p.ConfigRoots=$roots
            $ini=@(Get-EccPzServerIniCandidates -Profile $p)
            $selected=([string]$request.ini).Trim()
            if(!$selected -and $p.EccDesktop.config -match '\.ini$'){
                $configured=LocalPath ([IO.Path]::Combine($p.FolderPath,$p.EccDesktop.config))
                if([IO.File]::Exists($configured)){$selected=$configured}
            }
            $candidates=@($ini|Select-Object -Unique -First 100)
            if(!$selected -and $candidates.Count -ne 1){
                return @{entries=@();total=0;iniFiles=$candidates;note='Choose the active server INI and scan enabled mods.'}
            }
            if(!$selected){$selected=$candidates[0]}
            if($selected -notmatch '\.ini$'){Refuse 'Select a local INI file.'}
            $iniPath=LocalPath $selected
            if(![IO.File]::Exists($iniPath)){Refuse 'Server INI not found.'}
            $build=([string]$request.build).Trim()
            if(!$build){$build='42.0'}
            if($build -notmatch '^[1-9]\d{0,3}(\.\d{1,4}){0,3}$'){Refuse 'Enter a server build such as 42 or 42.1.0.'}
            $extra=''
            if($request.extra){
                $extra=LocalPath $request.extra
                if(![IO.Directory]::Exists($extra)){Refuse 'Extra mods folder not found.'}
            }
            if([string]$request.modKind -notin '','Item','Vehicle'){Refuse 'Choose items or vehicles.'}
            # Check the root locations before the existing module walks them.
            foreach($relative in 'mods','steamapps\workshop\content\108600'){[void](LocalPath (Join-Path $p.FolderPath $relative))}
            $parent=[IO.Directory]::GetParent($p.FolderPath)
            for($i=0;$i -lt 4 -and $parent;$i++){
                if($parent.Name -eq 'steamapps'){[void](LocalPath (Join-Path $parent.FullName 'workshop\content\108600'));break}
                $parent=$parent.Parent
            }
            $iniFolder=Split-Path $iniPath
            if((Split-Path $iniFolder -Leaf) -eq 'Server'){[void](LocalPath (Join-Path (Split-Path $iniFolder) mods))}
            $scan=Get-EccPzModCatalog -Profile $p -IniPath $iniPath -ExtraRoot $extra -BuildVersion $build
            $details=@{ini=$iniPath;build=$build;roots=@($scan.Roots);files=$scan.Files;enabled=$scan.Enabled;found=$scan.Found;missing=@($scan.Missing);warnings=@($scan.Warnings)}
            $items=$scan.Entries
            $note="Enabled mods: $($scan.Enabled). Found: $($scan.Found). Warnings: $($scan.Warnings.Count)."
        }else{
            if($tab -eq 'Vehicles'){$kind='Vehicle'}
            if(($game -notin 'Minecraft','Hytale','ProjectZomboid') -or ($kind -eq 'Vehicle' -and $game -ne 'ProjectZomboid')){
                Refuse 'That catalog is unavailable for this game.'
            }
            $path=LocalPath (Join-Path $config ($game+'Vanilla'+$kind+'Catalog.json'))
            if(![IO.File]::Exists($path)){$path=LocalPath (Join-Path $Root ('Config\'+$game+'Vanilla'+$kind+'Catalog.json'))}
            if(![IO.File]::Exists($path)){Refuse 'The selected catalog is missing from this ECC package.'}
            $items=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($path))
            if($game -eq 'Minecraft' -and $script:desktopImages){$items=Get-DesktopMinecraftItems $items}
            if($game -eq 'ProjectZomboid' -and $script:desktopImages){$items=Get-DesktopPzEntries $p $kind $items ([ref]$note)}
        }
    }
    $rows=[Collections.Generic.List[object]]::new()
    $total=0
    foreach($item in $items){
        if($tab -eq 'Commands'){
            $command=[string]$item.Command
            if(!$command -or $item.Category -eq 'Lifecycle' -or $command -in 'start','stop','restart','status'){continue}
            if($game -in 'Valheim','Satisfactory' -and ($command -match '^/?(?:server\.)?save' -or $item.Label -match '^save')){continue}
            if($command -match '[\p{Cc}]|(?i)(password|secret|token|apikey)\W'){continue}
            $label=[string]$item.Label
            $id=$label
            $source=[string]$item.Category
        }else{
            $id=[string]$item.FullType
            # Some Hytale asset directories contain spaces (Winter Holiday_Props).
            # Keep those IDs intact and quote them as a single argument below.
            if($id -notmatch '^[a-z0-9_.:/-]+\z' -and
               !($game -eq 'Hytale' -and $id -match '^[a-z0-9_.:/-]+(?: [a-z0-9_.:/-]+)+\z')){continue}
            $label=[string]$item.DisplayName
            if($tab -eq 'Modded'){
                $kind=$item.Kind
                if($request.modKind -and $request.modKind -ne $kind){continue}
                $source=[string]$item.ModName
            }
            elseif($item.DisplayCategory){$source=$item.DisplayCategory}else{$source='Vanilla'}
        }
        if($query -and "$label $id $source $($item.Command) $($item.ModId)".IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -lt 0){continue}
        $total++
        if($total -le [int]$request.offset -or $rows.Count -ge 60){continue}
        if($tab -ne 'Commands'){
            if($game -eq 'Minecraft'){$command="/give {player} $id {quantity}"}
            elseif($game -eq 'Hytale'){
                $target=if($id.Contains(' ')){'"'+$id+'"'}else{$id}
                $command="/give {player} $target --quantity={quantity}"
            }
            else{$command=(New-EccPzSpawnCommand -Kind $kind -FullType $id -Player '{player}' -Count 1) -replace ' 1$',' {quantity}'}
        }
        $row=@{id=$id;label=$label;command=$command;kind=$kind;source=$source}
        if($tab -ne 'Commands' -and $script:desktopImages){Add-DesktopThumbnail $game $kind $item $row}
        if($tab -eq 'Modded'){$row.script=$item.SourceFile;$row.mod=$item.ModId;$row.conflicts=$item.Conflicts}
        if($tab -eq 'Commands' -and $item.Tooltip -and $item.Tooltip -notmatch '(?i)password|secret|token|api.?key'){$row.tooltip=[string]$item.Tooltip}
        $rows.Add($row)
    }
    if(!$query -and !$total -and $tab -eq 'Commands'){
        $note='No console commands are defined for this profile. Use Server Control for process actions.'
    }
    @{entries=$rows.ToArray();total=$total;note=$note;details=$details;iniFiles=$candidates}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Get-DesktopCommandCatalog' $eccSpan $eccFailed}
    }
}

# One pending request per launched server. Store bounded candidate response lines
# and parse on the next explicit refresh rather than holding up the server loop.
$script:desktopRosters=@{}
# Execute has matched the launch PID and creation time. Never pass the request
# to a game adapter. Several legacy connection tests issue game commands.
function Test-DesktopTransport($key,$request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$true
    $protocol='Unknown'
    try{
        if($request.protocol -isnot [string] -or $request.protocol -cnotin 'PID','STDIN','RCON','Telnet','API','REST'){
            Refuse 'Choose a supported transport check.'
        }
        $protocol=$request.protocol
        $profile=$state.Profiles[$key]
        $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
        if(!$profile -or !$owner){Refuse 'This session no longer owns the server.'}
        if($protocol -eq 'PID'){
            $message='The managed process identity matches. Game readiness is untested.'
        }elseif($protocol -eq 'STDIN'){
            $handle=$state.StdinHandles[$key]
            if(!$handle -or ![object]::ReferenceEquals($handle,$owner.StandardInput)){
                Refuse 'No managed standard input handle is registered for this launch.'
            }
            $message='Managed standard input is registered. Input delivery is untested.'
        }else{
            $row=$profile.EccDesktop
            $expected=if($protocol -eq 'API'){'HTTPS API'}else{$protocol}
            if($row.protocol -ne $expected){Refuse 'Choose the command connection saved for this launch.'}
            $route=@{RCON='Rcon';Telnet='Telnet';API='SatisfactoryApi';REST='Rest'}[$protocol]
            Assert-DesktopListener $owner $profile $route 0
            $address=$profile[$route+'Host']
            if(!$address -or $address -eq 'localhost'){$address='127.0.0.1'}
            $port=[int]$profile[$route+'Port']
            if($protocol -in 'Telnet','RCON'){
                $password=$profile[$route+'Password']
                if([string]::IsNullOrWhiteSpace($password) -or $password -match '[\p{Cc}]'){
                    Refuse "Check the saved $protocol password."
                }
                $params=@{Address=$address;Port=$port;Password=$password;TimeoutMs=3000;LoginOnly=$true;CaptureDebug=($request.verbose -is [bool] -and $request.verbose)}
                $check=& $manager {
                    param($protocol,$params)
                    if($protocol -eq 'Telnet'){Invoke-TelnetCommand @params}else{Invoke-RconCommand @params}
                } $protocol $params
                if(!$check.Success){
                    if($check.Error -match 'authentication failed'){Refuse "$protocol login rejected."}
                    Refuse "$protocol login unconfirmed. Check the listener, credentials and timeout."
                }
                $message="$protocol login accepted. No game command sent."
            }else{
                $game=& $manager {param($p) _NormalizeGameIdentity (_GetProfileKnownGame $p)} $profile
                if($game -ne @{API='satisfactory';REST='palworld'}[$protocol]){Refuse 'Unsupported game for this connection.'}
                if($address -eq '::1'){$address='[::1]'}
                $check=& $manager {
                    param($protocol,$address,$port,$p)
                    if($protocol -eq 'API'){
                        Invoke-SatisfactoryApiRequest -Address $address -Port $port -Token $p.SatisfactoryApiToken -Function QueryServerState -TimeoutMs 3000 -DesktopLocal
                    }else{
                        Invoke-PalworldRestRequest -RestHost $address -Port $port -Password $p.RestPassword -Profile $p -Method GET -Endpoint '/v1/api/info' -ReturnMeta -DesktopLocal
                    }
                } $protocol $address $port $profile
                if($check.Status -in 401,403){Refuse "$protocol authorization rejected."}
                if(!$check.Success){Refuse "$protocol query failed. Check the connection, credentials and server response."}
                if($protocol -eq 'REST' -and [string]::IsNullOrWhiteSpace($check.Parsed.servername)){
                    Refuse 'REST response did not contain server information.'
                }
                $message=if($protocol -eq 'REST'){'REST server information received.'}else{'API QueryServerState succeeded.'}
            }
        }
        if($request.verbose -is [bool] -and $request.verbose){
            $message+=" Checked the owned process via $protocol. No game command was sent."
        }
        $eccFailed=$false
        @{status='reachable';message=$message;protocol=$protocol;elapsedMs=$eccSpan.ElapsedMilliseconds}
    }finally{
        if($script:eccWork){Complete-EccSpan 'Test-DesktopTransport' $eccSpan $eccFailed}
        $level=if($eccFailed){'WARN'}else{'INFO'}
        $outcome=if($eccFailed){'failed'}else{'passed'}
        $script:launcherChecks.Add(@{prefix=$key;level=$level;text=("$protocol check $outcome in {0} ms." -f $eccSpan.ElapsedMilliseconds)})
    }
}

function Reset-DesktopRosterSource($tail,$source){
    $entry=$state.RunningServers[$tail.Key]
    if(!$entry -or ![object]::ReferenceEquals($tail.Launch,$entry)){return}
    $probe=$script:desktopRosters[$tail.Key]
    if($probe -and [object]::ReferenceEquals($probe.source,$source)){$probe.invalid=$true}
    if($entry.DesktopRoster -and [object]::ReferenceEquals($entry.DesktopRoster.source,$source)){
        $entry.DesktopRoster=$null
        if($entry.DesktopIdle){$entry.DesktopIdle.emptySince=$null}
    }
}

function Test-UnverifiedDesktopRoster($profile){
    # Family names can survive an upgrade. In particular, bedrock_server.exe
    # must never enter the Java log parser or consume its "list" response.
    return $profile.EditionId -in 'bed','terraria','rust','ase','asa' -or
        $profile.KnownGame -in 'Terraria','Rust','Ark' -or
        $profile.Executable -match '(^|[\\/])(bedrock_server|TerrariaServer|RustDedicated|ShooterGameServer|ArkAscendedServer)\.exe$'
}
function Observe-DesktopPlayers($key,[string]$line,$source=$null){
    if(Test-UnverifiedDesktopRoster $state.Profiles[$key]){return}
    $probe=$script:desktopRosters[$key]
    if($probe -and $line.Length -gt 8192 -and [object]::ReferenceEquals($source,$probe.source)){$probe.invalid=$true}
    if($line.Length -gt 8192){return}
    if($state.Profiles[$key].KnownGame -eq 'Valheim'){
        # Classic GameLogParser observations are advisory. Never populate the
        # trusted roster used by idle shutdown, draining or command targeting.
        $entry=$state.RunningServers[$key]
        if(!$entry -or $line -match '[<>]|(?i)(password|secret|token|authorization)\W'){return}
        if($line -match '\bConnections\s+(\d{1,4})\b|\bPlayer (?:joined|connection lost) server\b.*?\bnow (\d{1,4}) player\(s\)'){
            $count=[int]($Matches[1]+$Matches[2])
            $now=[datetime]::UtcNow
            $entry.ValheimSample=@{Count=$count;Observed=$now;Until=$now.AddSeconds(30)}
            if(!$count){$entry.ValheimNames=@{}}
        }elseif($line -match 'Got character ZDOID from\s+([^\p{Cc}]{1,64}?)\s*:\s*(-?\d{1,20}):-?\d+'){
            if(!$entry.ValheimNames){$entry.ValheimNames=@{}}
            if($entry.ValheimNames.Count -lt 256){$entry.ValheimNames[$Matches[2]]=$Matches[1].Trim()}
        }elseif($entry.ValheimNames -and $line -match 'Destroying abandoned non persistent zdo\s+(-?\d{1,20}):-?\d+\b'){
            $entry.ValheimNames.Remove($Matches[1])
        }
        return
    }
    # Process only the current launch's tail. Never use an observed join as a
    # confirmed count or a command target. No disk scans or background polling.
    $eventLine=$line -match 'joined (?:the game|world)|left the game|fully connected|disconnect|Connection remove|Removing player|PlayerSpawnedInWorld|left with reason'
    if(!$eventLine -and !$probe){return}
    if($line -match '(?i)(password|secret|token|authorization)\W' -or $line -match '<[^>]+>\s|[\r\n]|\[[^\]]*\bchat\b'){
        if($probe.game -eq 'Hytale' -and $line -match '\(\s*\d+\s*\)\s*:'){$probe.invalid=$true}
        return
    }
    if($eventLine){
        $entry=$state.RunningServers[$key]
        if(!$entry){return}
        $name='';$id='';$joined=$false
        switch($state.Profiles[$key].KnownGame){
            Minecraft {
                if($line -match '^(?:\[[\d:./ -]+\]\s*)?(?:\[Server thread/INFO\]\s*:?\s*)?([A-Za-z0-9_]{1,16}) (joined|left) the game\s*$'){
                    $name=$Matches[1];$joined=$Matches[2] -eq 'joined'
                }
            }
            ProjectZomboid {
                if($line -notmatch '^\[[\d:./ -]+\]\s+'){break}
                if($line -match '^\[[^\]]+\]\s+(\d{1,20})\s+"([^"]+)"\s+fully connected\b'){
                    $id=$Matches[1];$name=$Matches[2];$joined=$true
                }elseif($entry.DesktopObserved -and $line -match '^\[[^\]]+\]\s+Connection (?:disconnect|remove)\b.*?\bid=(\d{1,20})\b'){
                    $id=$Matches[1]
                    foreach($item in $entry.DesktopObserved.get_Values()){if($item.id -eq $id){$name=$item.name;break}}
                }elseif($line -match '^\[[^\]]+\]\s+"([^"]+)"\s+disconnected\b'){$name=$Matches[1]}
            }
            '7DaysToDie' {
                if($line -notmatch '^(?:\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\s+\S+ INF )?(?:GMSG:|PlayerSpawnedInWorld\b|Player disconnected:)'){break}
                if($line -match "(?:^| INF )GMSG:\s+Player\s+'([^']+)'\s+(joined|left) the game\b"){
                    $name=$Matches[1];$joined=$Matches[2] -eq 'joined'
                }elseif($line -match "(?:^| INF )(PlayerSpawnedInWorld|Player disconnected:).*?PlayerName='([^']+)'"){
                    $name=$Matches[2];$joined=$Matches[1] -eq 'PlayerSpawnedInWorld'
                }
            }
            Hytale {
                if($line -notmatch '^\s*(?:\[[\d:./ -]+\s+INFO\]\s*)?\[(?:World\||Universe\|P\]|Hytale\])'){break}
                if($line -match "\[World\|[^\]]+\]\s+Player\s+'([^']+)'\s+joined world\b"){$name=$Matches[1];$joined=$true}
                elseif($line -match "\[Universe\|P\]\s+Removing player\s+'([^']+)'" -or $line -match '\[Hytale\].*? - (.+?) at .+ left with reason:'){$name=$Matches[1]}
            }
        }
        if($name -match '^[\p{L}\p{N}_. -]{1,64}$' -and $name.Trim()){
            if($source){
                if(!$source.ActivityEligible -and !$source.ReadyEligible){return}
                $current=$false
                foreach($tail in $tails){
                    if(!$tail.Closed -and $tail.Key -eq $key -and [object]::ReferenceEquals($tail.Launch,$entry) -and
                       $tail.Readers.ContainsValue($source)){$current=$true;break}
                }
                if(!$current -or $source.History){return}
                # Keep the visit on the launch even if both edges fell between
                # polls or a manual refresh replaces the roster before a tick.
                if($joined){$entry.DesktopVisit=$true}
                $entry.DesktopActivityAt=[datetime]::UtcNow
                if($entry.DesktopIdle){$entry.DesktopIdle.emptySince=$null}
            }
            $entry.DesktopRoster=$null
            if($probe){$script:desktopRosters.Remove($key)}
            if(!$entry.DesktopObserved){$entry.DesktopObserved=@{}}
            $seen=$entry.DesktopObserved
            $now=[datetime]::UtcNow
            foreach($prior in @($seen.get_Values())){
                if($prior.until -le $now -or ($id -and $prior.id -eq $id)){$seen.Remove($prior.name)}
            }
            if(!$joined){$seen.Remove($name)}
            elseif($seen.get_Count() -lt 512){$seen[$name]=@{name=$name;id=$id;until=$now.AddSeconds(30)}}
            return
        }
    }
    if(!$probe -or $probe.invalid -or [datetime]::UtcNow -gt $probe.until){return}
    if(![object]::ReferenceEquals($source,$probe.source)){return}
    if($source -and $source.Reader.ResetReason -in 'Replaced','Truncated'){$probe.invalid=$true;return}
    if($probe.lines.Count -ge 512 -or $probe.length+$line.Length -gt 65536){$probe.invalid=$true;return}
    if($probe.game -in 'Minecraft','7DaysToDie'){
        # The shared display parsers accept a final summary and deduplicate
        # names. Require a single explicit total for a complete desktop reply.
        $summary=if($probe.game -eq 'Minecraft'){
            $line -match '^(?:\[[\d:./ -]+\]\s*)?(?:\[(?:Server thread/)?INFO\]\s*:?\s*)?(?:\[minecraft/MinecraftServer\]:\s*)?There are (\d+) of a max of \d+ players? online:\s*(.*)$'
        }else{
            $line -match '^(?:\[TELNET\]\s*)?(?:\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\s+\S+\s+\w+\s+)?(?:Total of (\d+) in the game|Players? online:\s*(\d+))\.?\s*$'
        }
        if($summary){
            if($null -ne $probe.expected){$probe.invalid=$true;return}
            $value=if($Matches[1]){$Matches[1]}else{$Matches[2]}
            $total=0
            if(![int]::TryParse($value,[ref]$total)){$probe.invalid=$true;return}
            $probe.expected=$total
            if(!$probe.expected -and $probe.game -eq 'Minecraft' -and $Matches[2]){$probe.invalid=$true;return}
        }
    }
    if($probe.game -eq 'Hytale'){
        if($line -match '^\s*(?:\[\d{4}/\d{2}/\d{2}\s+\d{2}:\d{2}:\d{2}\s+INFO\]\s*)?\[CommandManager\]\s+Console executed command:\s*(.*)$'){
            if($probe.who){$probe.invalid=$true;return}
            if($Matches[1].Trim() -eq 'who'){$probe.who=$true}
        }
        if($probe.who -and $line -match '^\s*([\p{L}\p{N}_.-][\p{L}\p{N}_. -]{0,127}?)\s*\('){
            $probe.worlds[$Matches[1].Trim()]=$true
            $probe.settle=[datetime]::UtcNow.AddMilliseconds(400)
        }
    }
    if($probe.game -eq 'ProjectZomboid'){
        $line=$line -replace '^(?:\[[\d:./ -]+\]\s*)?LOG\s*:\s*General\b[^<>]*>\s*',''
        if($line -match '^Players connected\s*\((\d{1,4})\):\s*$'){
            if($null -ne $probe.expected){$probe.invalid=$true;return}
            $probe.expected=[int]$Matches[1]
            return
        }
        if($null -eq $probe.expected -or $line -notmatch '^-\s*(.+)$'){return}
        $line=$Matches[1].Trim().TrimEnd('.')
    }
    $probe.lines.Add($line)
    $probe.length+=$line.Length
}
function Get-DesktopPlayers($key,$request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $observed=[datetime]::UtcNow
    $profile=$state.Profiles[$key]
    $entry=$state.RunningServers[$key]
    if(Test-UnverifiedDesktopRoster $profile){
        if($script:desktopRosters){$script:desktopRosters.Remove($key)}
        if($entry){$entry.DesktopRoster=$null}
        # A successful empty array would be cached as zero by the Players tab.
        Refuse 'Player count unknown. This edition has no verified roster reader. Check the game server directly before stopping it.'
    }
    $observations=@()
    if($entry.DesktopObserved){
        $observations=@($entry.DesktopObserved.get_Values() | Where-Object {$_.until -gt $observed})
    }
    $ids=@{}
    if($entry -and $profile.KnownGame -eq 'Valheim'){
        $summary=if($entry.ValheimSample.Until -gt $observed){"Last reported connections: $($entry.ValheimSample.Count)."}else{'No recent connection count.'}
        $joins=@(if($entry.ValheimNames){$entry.ValheimNames.Values | Sort-Object -Unique})
        return @{players=@();observed=$joins;playerIds=@();pending=$false;note="$summary Valheim log observations cannot be used for commands or idle shutdown."}
    }
    if(!$profile -or $profile.EccDesktop.protocol -eq 'Disabled'){Refuse 'Enable the server command connection before refreshing players.'}
    $game=& $manager {param($p) _GetProfileKnownGame $p} $profile
    $probe=$script:desktopRosters[$key]
    if($probe -and ($probe.owner -ne $request.started -or $probe.process -ne $request.pid -or
        ![object]::ReferenceEquals($probe.launch,$entry))){
        $script:desktopRosters.Remove($key)
        $probe=$null
    }
    $names=@()
    $confirmedCount=$null
    $note=''
    if($game -eq 'Palworld'){
        $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
        Assert-DesktopListener $owner $profile Rest 8212
        $body=& $manager {
            param($p)
            $address=if($p.RestHost){$p.RestHost}else{'127.0.0.1'}
            $port=if($p.RestPort){$p.RestPort}else{8212}
            if($address -eq '::1'){$address='[::1]'}
            try {
                Invoke-PalworldRestRequest -RestHost $address -Port $port -Password $p.RestPassword -Endpoint '/v1/api/players' -Method GET -Profile $p -ReturnMeta -DesktopLocal
            } catch {
                throw 'Palworld roster refresh failed during REST request.'
            }
        } $profile
        if(!$body.Success){
            # Never forward response text, URLs or transport exceptions to the idle log.
            switch ([string]$body.Status){
                '401' {Refuse 'Palworld rejected REST authentication (401). Check the saved admin credentials.'}
                '403' {Refuse 'Palworld denied roster access (403). Check the REST credentials and permissions.'}
                '404' {Refuse 'Palworld player endpoint missing (404). Check the REST port and server version.'}
                default {
                    if([string]$body.Status -match '^[1-5][0-9]{2}$'){Refuse "Palworld roster returned HTTP $($body.Status). Check the server REST log."}
                    Refuse 'Palworld REST did not respond successfully. Check the protocol, certificate trust and server readiness.'
                }
            }
        }
        if($body.Parsed.players -isnot [array]){Refuse 'The REST response did not contain a player list.'}
        $names=@($body.Parsed.players|ForEach-Object {$_.name})
        if($names.Count -ne $body.Parsed.players.Count -or @($names|Where-Object {$_ -isnot [string] -or !$_.Trim()}).Count){Refuse 'Invalid REST player record.'}
        foreach($player in $body.Parsed.players){
            if($ids.ContainsKey($player.name)){$ids[$player.name]=''}
            else{$ids[$player.name]=[string]$player.userId}
        }
    }elseif($game -eq 'Satisfactory'){
        # The display alias defaults an absent count to zero. Idle decisions
        # require the actual numeric field, never the formatted display text.
        Assert-DesktopListener $state.PriorityLaunchJobs[$key+':Server'].Owner $profile SatisfactoryApi 7777
        $response=& $manager {
            param($p)
            $address=if($p.SatisfactoryApiHost){$p.SatisfactoryApiHost}else{'127.0.0.1'}
            $port=if($p.SatisfactoryApiPort){$p.SatisfactoryApiPort}else{7777}
            if($address -eq '::1'){$address='[::1]'}
            Invoke-SatisfactoryApiRequest -Address $address -Port $port -Token $p.SatisfactoryApiToken -Function QueryServerState -TimeoutMs 2000 -DesktopLocal
        } $profile
        $count=$response.Data.serverGameState.numConnectedPlayers
        if(!$response.Success -or ($count -isnot [int] -and $count -isnot [long]) -or $count -lt 0 -or $count -gt [int]::MaxValue){
            Refuse 'The server did not report a valid player count.'
        }
        $confirmedCount=[int]$count
        $note="Connected players: $confirmedCount. Player names unavailable."
    }else{
        if($probe -and [datetime]::UtcNow -ge $probe.until){
            $script:desktopRosters.Remove($key)
            if($game -eq 'Hytale'){Refuse 'Hytale who expired. Check the console command marker and world counts in Live Logs.'}
            $probe=$null
        }
        if(!$probe){
            $command=@{Minecraft='list';Hytale='who';ProjectZomboid='players';'7DaysToDie'='listplayers'}[$game]
            if(!$command){Refuse 'This server does not provide a supported online player list.'}
            $probe=@{game=$game;owner=$request.started;process=$request.pid;launch=$entry;sent=$observed;until=$observed.AddSeconds(8);lines=[Collections.Generic.List[string]]::new();length=0}
            if($game -eq 'Hytale'){$probe.worlds=@{}}
            if($game -in 'Hytale','Minecraft' -or (!$profile.TelnetPassword -and !$profile.RconPassword)){
                # Do not consume a previous command from unread log bytes.
                foreach($tail in $tails){
                    if($tail.Closed -or $tail.Key -ne $key -or ![object]::ReferenceEquals($tail.Launch,$entry)){continue}
                    foreach($path in $tail.Readers.Keys){
                        $candidate=$tail.Readers[$path]
                        if($candidate.ReadyEligible -and !$candidate.History -and !$candidate.Reader.BufferedChars -and !$candidate.Reader.Error -and
                           [IO.File]::Exists($path) -and $candidate.Reader.Position -eq [IO.FileInfo]::new($path).Length){
                            $probe.source=$candidate
                            $probe.tail=$tail
                            $probe.path=$path
                            break
                        }
                    }
                }
                if(!$probe.source -and $game -eq 'Hytale'){Refuse 'Hytale who paused. Check that the active server log is readable and caught up.'}
            }
            $script:desktopRosters[$key]=$probe
            try{
                $response=Send-DesktopServerMessage $key @{mode='command';text=$command}
                if($response.route -eq 'STDIN'){
                    if(!$probe.source){Refuse 'Roster paused. Check that the active server log is readable and caught up.'}
                }else{
                    $probe.source=$null
                    $probe.direct=$true
                    $text=$response.reply
                    if($text.Length -ge 4099 -and $text.EndsWith('...')){Refuse 'The roster response was truncated.'}
                    $label="[$($response.route)] $($profile.GameName): "
                    if($text.StartsWith($label,[StringComparison]::OrdinalIgnoreCase)){$text=$text.Substring($label.Length)}
                    foreach($line in ($text -split '\r?\n')){Observe-DesktopPlayers $key $line}
                }
            }catch{
                $script:desktopRosters.Remove($key)
                if($request.action -ne 'Players' -or !$observations.Count){throw}
                $entry.DesktopRoster=$null
                return @{pending=$false;players=@();playerIds=@();observed=@($observations.name);note='Roster query failed. Recent joins are unconfirmed.'}
            }
        }
        # Freshness starts at command dispatch, not when a slow reader returns.
        $observed=$probe.sent
        if($probe.invalid -or ($probe.source -and ($probe.tail.Closed -or
           ![object]::ReferenceEquals($probe.source,$probe.tail.Readers[$probe.path]) -or
           $probe.source.Reader.ResetReason -in 'Replaced','Truncated'))){
            $script:desktopRosters.Remove($key)
            if($game -eq 'Hytale'){Refuse 'Hytale who interrupted. Check for a rotated log or oversized response.'}
            Refuse 'Roster interrupted. Check for a rotated log or incomplete response.'
        }
        $parsed=& $manager {
            param($probe)
            $text=$probe.lines -join [environment]::NewLine
            switch($probe.game){
                Minecraft {_ParseMinecraftPlayersText $text}
                Hytale {_ParseHytaleWhoText $text}
                '7DaysToDie' {_Parse7DaysToDiePlayersResponse $text}
                ProjectZomboid {@{Available=($null -ne $probe.expected -and $probe.lines.Count -eq $probe.expected);Count=$probe.expected;Names=$probe.lines.ToArray()}}
            }
        } $probe
        if($game -in 'Minecraft','7DaysToDie' -and ($null -eq $probe.expected -or $probe.expected -ne $parsed.Count)){
            $parsed.Available=$false
        }
        if($probe.source -and ($probe.source.Reader.BufferedChars -or $probe.source.Reader.Error -or
            $probe.source.Reader.Position -ne [IO.FileInfo]::new($probe.path).Length)){$parsed.Available=$false}
        if($game -eq 'Hytale'){
            $entry.DesktopWhoNote=$parsed.Note
            # A quiet gap between batches is insufficient when this launch
            # previously reported another world. Wait for all known rows.
            if($entry.DesktopWhoWorlds){
                foreach($world in $entry.DesktopWhoWorlds.get_Keys()){
                    if(!$probe.worlds.ContainsKey($world)){$parsed.Available=$false;break}
                }
            }
            if(!$parsed.Available -or !$probe.settle -or [datetime]::UtcNow -lt $probe.settle){
                $parsed.Available=$false
                $entry.DesktopWhoNote='Waiting for complete Hytale who output. Check the active log for all world counts.'
            }
        }
        if(!$parsed.Available -or $parsed.Count -ne $parsed.Names.Count){
            # Keep the continuity deadline private while awaiting STDIN.
            # Draining, targeting and explicit stops must lose the old roster.
            if($entry.DesktopRoster){$probe.priorUntil=$entry.DesktopRoster.Until}
            $entry.DesktopRoster=$null
            if($probe.direct){$script:desktopRosters.Remove($key);Refuse 'No complete roster was received.'}
            if($request.action -eq 'Players' -and $observations.Count -and [datetime]::UtcNow -ge $observed.AddSeconds(2)){
                $entry.DesktopRoster=$null
                return @{pending=$false;players=@();playerIds=@();observed=@($observations.name);note='No complete roster yet. Recent joins are unconfirmed.'}
            }
            if([datetime]::UtcNow -lt $probe.until){
                return @{pending=$true;players=@();note='Waiting for the server roster.'}
            }
            $script:desktopRosters.Remove($key)
            Refuse 'No complete roster was received. Check Live Logs and refresh again.'
        }
        $script:desktopRosters.Remove($key)
        if($game -eq 'Hytale'){$entry.DesktopWhoWorlds=$probe.worlds}
        $names=$parsed.Names
        if($game -eq '7DaysToDie'){
            foreach($line in $probe.lines){
                if($line -match '\bid\s*=\s*(\d{1,20})\s*,\s*(?:name\s*=\s*)?"?([^",]+)"?\s*,'){
                    $name=$Matches[2].Trim()
                    if($ids.ContainsKey($name)){$ids[$name]=''}else{$ids[$name]=$Matches[1]}
                }
            }
        }elseif($game -eq 'ProjectZomboid'){
            foreach($item in $observations){$ids[$item.name]=$item.id}
        }
    }
    # A display name shared by two accounts cannot safely identify either one.
    $unique=@{}
    foreach($name in $names){
        if($name -isnot [string] -or !$name.Trim() -or $name -notmatch '^[\p{L}\p{N}_. -]{1,64}$'){continue}
        if($unique.ContainsKey($name)){$unique[$name]=$null}else{$unique[$name]=$name}
    }
    $players=@($unique.get_Values()|Where-Object {$_}|Sort-Object)
    if($game -ne 'Satisfactory'){$confirmedCount=$names.Count}
    if($null -ne $confirmedCount -and $state.RunningServers[$key]){
        if(![object]::ReferenceEquals($state.RunningServers[$key],$entry) -or $observed -lt $entry.StartTime -or
           $observed -lt [datetime]::UtcNow.AddSeconds(-15)){Refuse 'The roster belongs to an expired query or a previous launch.'}
        $entry.DesktopRoster=@{Count=[int]$confirmedCount;Observed=$observed;Until=$observed.AddSeconds(30);source=$probe.source}
    }
    if($names.Count -gt $players.Count){$note='Some names could not be used safely as command targets.'}
    $idUses=@{}
    foreach($id in $ids.get_Values()){if($id){$idUses[$id]++}}
    $playerIds=@(foreach($name in $players){
        if($ids[$name] -cmatch '^[A-Za-z0-9_:-]{1,64}$' -and $idUses[$ids[$name]] -eq 1){@{name=$name;id=$ids[$name]}}
    })
    if($entry.DesktopObserved){
        foreach($item in @($entry.DesktopObserved.get_Values())){if($item.name -cnotin $players){$entry.DesktopObserved.Remove($item.name)}}
    }
    @{players=$players;note=$note;pending=$false;playerIds=$playerIds;observed=@()}

    }catch{
        $eccFailed=$_
        if($entry){$entry.DesktopRoster=$null}
        throw
    }
    finally{
        if($script:eccWork){Complete-EccSpan 'Get-DesktopPlayers' $eccSpan $eccFailed}
    }
}
