# Read-only worker. Return only fixed guidance and locally validated repair candidates.
function Get-EccJoinRequirements($p,$row){
    # A pack declaration, subscription or local file alone never proves a client
    # requirement. Keep raw IDs, filenames, launch text and config values private.
    $empty=@{version='';loader='';modCount=$null;modSource='';required=@();clientRequiredCount=$null;clientPacksRequired=$null}
    $facts=$empty.Clone()
    $budget=@{entries=0;clock=[Diagnostics.Stopwatch]::StartNew()}
    function Read-JoinMetadata($path){
        $file=LocalPath $path
        if(!(Test-EccLocalEntry $file)){return}
        if([IO.FileInfo]::new($file).Length -gt 128KB){throw 'Large metadata'}
        [Ecc.ConfigFiles]::Read($file,$null).Text
    }
    function Add-JoinCount([int]$count,[string]$label){
        if($null -eq $facts.modCount){
            $facts.modCount=0
            $facts.modSource=($facts.modSource+' '+$label).Trim()
        }
        $facts.modCount+=$count
    }
    function Measure-JoinFolder($relative,$pattern,$label,$exclude='',$marker=''){
        # One directory only. No archive reads, recursive inventory or hashing.
        $dir=LocalPath "$root\$relative"
        if(!(Test-EccLocalEntry $dir -Directory)){return}
        $count=0
        foreach($entry in [IO.DirectoryInfo]::new($dir).EnumerateFileSystemInfos()){
            if(++$budget.entries -gt 1024 -or $budget.clock.ElapsedMilliseconds -gt 450){throw 'Folder budget'}
            if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Linked entry'}
            $name=$entry.Name
            if($name -match '^\.|^ECC[-_.]|\.disabled$' -or ($exclude -and $name -match $exclude)){continue}
            if($entry -is [IO.FileInfo]){
                if($pattern -and $name -match $pattern -and $entry.Length){$count++}
            }elseif($marker){
                $leaf=if($marker -eq '.uplugin'){$name+$marker}else{$marker}
                $path=[IO.Path]::Combine($entry.FullName,$leaf)
                if((Test-EccLocalEntry $path) -and [IO.FileInfo]::new($path).Length){$count++}
            }
        }
        Add-JoinCount $count $label
    }
    function Get-ExplicitJoinFiles($pack,$text){
        # Inspect only the client field in the local index. Never follow paths,
        # infer a client default or load URLs, hashes and provider metadata.
        if(($pack.formatVersion -isnot [int] -and $pack.formatVersion -isnot [long]) -or $pack.formatVersion -ne 1 -or
            $pack.files -isnot [array] -or $pack.files.Count -gt 512 -or !$pack.files.Count){return}
        $paths=@{};$explicit=0;$required=0
        foreach($item in $pack.files){
            $relative=$item.path
            if($item -isnot [pscustomobject] -or $relative -isnot [string] -or $relative.Length -gt 260 -or
                $relative -match '(?:^|/)(?:$|[. /])|[. ](?:/|$)|[\\:*?"<>|\p{Cc}\p{Cf}]' -or $paths.ContainsKey($relative)){return}
            $paths[$relative]=$true
            if(!$item.PSObject.Properties['env']){continue}
            if($item.env -isnot [pscustomobject]){return}
            if(!$item.env.PSObject.Properties['client']){continue}
            $client=$item.env.client
            if($client -isnot [string] -or $client -cnotin 'required','optional','unsupported'){return}
            $explicit++
            if($client -ceq 'required'){$required++}
        }
        # ConvertFrom-Json can discard duplicate keys. Withhold a count if the
        # original declaration and the projected client/path fields disagree.
        if(!$explicit -or [regex]::Matches($text,'(?i)"client"\s*:').Count -ne $explicit -or
            [regex]::Matches($text,'(?i)"path"\s*:').Count -ne $paths.Count -or
            [regex]::Matches($text,'(?i)"(?:formatVersion|files)"\s*:').Count -ne 2){return}
        return $required
    }
    function Read-JoinJavaPack {
        $versions=@{};$loaders=@{}
        $clientCount=$null
        $labels=@{fabric='Fabric';quilt='Quilt';forge='Forge';neoforge='NeoForge'}
        foreach($marker in 'manifest.json','modrinth.index.json','variables.txt'){
            $text=Read-JoinMetadata "$root\$marker"
            if($null -eq $text){continue}
            $version=$null
            if($marker -eq 'variables.txt'){
                if(!(Test-EccLocalEntry "$root\start.bat") -and !(Test-EccLocalEntry "$root\run.bat")){continue}
                foreach($key in 'MINECRAFT_VERSION','MODLOADER'){
                    $rows=[regex]::Matches($text,'(?im)^[ \t]*'+$key+'[ \t]*=([^\r\n]*)')
                    if($rows.Count -gt 1){throw 'Conflicting pack settings'}
                    if(!$rows.Count){continue}
                    $value=$rows[0].Groups[1].Value.Trim() -replace '^"([^"]+)"$','$1'
                    if($key -eq 'MINECRAFT_VERSION'){$version=$value}
                    elseif($labels.ContainsKey($value)){$loaders[$labels[$value]]=$true}
                    else{throw 'Unknown loader'}
                }
            }else{
                if($text -notmatch '^\s*\{' -or $text -match '\\u[0-9a-f]{4}[\w-]*"\s*:'){throw 'Invalid declaration'}
                $pack=ConvertFrom-Json -InputObject $text -ErrorAction Stop
                if($marker -eq 'manifest.json'){
                    if($pack.manifestType -isnot [string] -or $pack.manifestType -cne 'minecraftModpack'){continue}
                    if([regex]::Matches($text,'(?i)"minecraft"\s*:').Count -ne 1 -or
                        [regex]::Matches($text,'(?i)"version"\s*:').Count -gt 1+[int][bool]$pack.PSObject.Properties['version']){throw 'Repeated declaration'}
                    $version=$pack.minecraft.version
                    foreach($loader in $pack.minecraft.modLoaders){
                        if($loader.primary -isnot [bool] -or !$loader.primary){continue}
                        if($loader.id -isnot [string] -or $loader.id -notmatch '\A(forge|neoforge|fabric|quilt)-[0-9][a-z0-9.+_-]{0,63}\z'){throw 'Unknown loader'}
                        $loaders[$labels[$Matches[1]]]=$true
                    }
                }else{
                    if($pack.game -isnot [string] -or $pack.game -cne 'minecraft' -or $pack.dependencies -isnot [pscustomobject] -or
                        [regex]::Matches($text,'(?i)"(?:game|dependencies|minecraft)"\s*:').Count -ne 3){throw 'Wrong or ambiguous game'}
                    $version=$pack.dependencies.minecraft
                    $clientCount=Get-ExplicitJoinFiles $pack $text
                    foreach($key in 'forge','neoforge','fabric-loader','quilt-loader'){
                        if($pack.dependencies.$key -is [string] -and $pack.dependencies.$key -match '\A[0-9][a-z0-9.+_-]{0,63}\z'){
                            $loaders[$labels[($key -replace '-loader$','')]]=$true
                        }
                    }
                }
            }
            if($version -isnot [string] -or $version -cnotmatch '\A1\.[0-9]{1,3}(?:\.[0-9]{1,3})?\z'){throw 'Unknown game version'}
            $versions[$version]=$true
        }
        if($versions.Count -eq 1 -and $loaders.Count -le 1){
            $facts.version=@($versions.Keys)[0]
            if($loaders.Count){$facts.loader=@($loaders.Keys)[0]}
            $facts.clientRequiredCount=$clientCount
            $facts.modSource='Server pack declaration.'
        }
    }
    function Measure-JoinWorld {
        $props=Read-JoinMetadata "$root\server.properties"
        $setting=[regex]::Matches($props,'(?im)^[ \t]*texturepack-required[ \t]*[=:]([^\r\n]*)')
        if($setting.Count -eq 1 -and $setting[0].Groups[1].Value.Trim() -cmatch '^(true|false)\z'){
            $facts.clientPacksRequired=$Matches[1] -ceq 'true'
        }
        $levels=[regex]::Matches($props,'(?im)^[ \t]*level-name[ \t]*=([^\r\n]*)')
        if($levels.Count -ne 1){return}
        $name=$levels[0].Groups[1].Value.Trim()
        if($name -notmatch '\A[\w .()-]{1,100}\z' -or $name -match '^[ .]|[ .]$|^(?:con|aux|nul|prn|com\d|lpt\d)(?:\.|$)'){return}
        foreach($kind in 'behavior','resource'){
            $list=Read-JoinMetadata "$root\worlds\$name\world_$($kind)_packs.json"
            if($null -eq $list){continue}
            if($list -notmatch '^\s*\['){throw 'World list'}
            $seen=@{}
            foreach($item in (ConvertFrom-Json -InputObject $list -ErrorAction Stop)){
                $id=$item.pack_id
                if($id -isnot [string] -or $id -notmatch '\A[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\z' -or
                    [guid]$id -eq [guid]::Empty -or $seen.ContainsKey($id) -or $seen.Count -ge 512 -or
                    $item.version -isnot [array] -or $item.version.Count -ne 3){throw 'World reference'}
                foreach($v in $item.version){if(($v -isnot [int] -and $v -isnot [long]) -or $v -lt 0 -or $v -gt 65535){throw 'World revision'}}
                $seen[$id]=$true
            }
            Add-JoinCount $seen.Count 'Selected world pack references'
        }
    }
    try{
        $game=@{mc='Minecraft';pz='ProjectZomboid';vh='Valheim';hy='Hytale';pw='Palworld';sf='Satisfactory';dz='7DaysToDie';spt='SPT';terraria='Terraria';rust='Rust';ark='Ark'}[$row.id]
        $edition=[string]$p.EditionId
        if(!$game -or ($p.KnownGame -and $p.KnownGame -ne $game) -or ($row.editionId -and $edition -ne $row.editionId) -or
            ($edition -and @{bed='mc';asa='ark';ase='ark';rust='rust';terraria='terraria'}[$edition] -ne $row.id)){return $empty}
        $root=LocalPath $p.FolderPath
        if(!(Test-EccLocalEntry $root -Directory)){return $empty}
        $launcher=[IO.Path]::GetFileName([string]$p.Executable)
        switch($row.id){
            mc {
                $bed=Test-EccLocalEntry "$root\bedrock_server.exe"
                if($edition -eq 'bed' -or $launcher -eq 'bedrock_server.exe' -or $bed){
                    if($bed -and $launcher -eq 'bedrock_server.exe'){Measure-JoinWorld}
                    break
                }
                try{Read-JoinJavaPack}catch{} # Independent file count can still be useful.
                Measure-JoinFolder 'mods' '\.jar$' 'Local mod JAR files' '^(?:server|minecraft_server.*)\.jar$'
            }
            ark {
                if($edition -eq 'asa' -and $p.LaunchArgs -match '(?:^|\s)-mods=' -and $p.EccDesktop.ascendedMods.order.Count -le 1024){
                    $selected=Get-EccAscendedModSelection $p $row.revision
                    Add-JoinCount $selected.enabled.Count 'Ascended launch mod IDs'
                }elseif($edition -eq 'ase' -and $launcher -eq 'ShooterGameServer.exe' -and $p.LaunchArgs -notmatch '(?:^|[\s?-])(?:activemods|gamemodids|mods)\s*='){
                    $ini=Read-JoinMetadata "$root\ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini"
                    $server=$false;$value=$null
                    foreach($line in ($ini -split '\r?\n')){
                        if($line -match '^\s*\[([^\]]+)\]'){$server=$Matches[1] -eq 'ServerSettings'}
                        elseif($server -and $line -match '^\s*ActiveMods\s*=(.*)$'){
                            if($null -ne $value){return $empty}
                            $value=$Matches[1].Trim()
                        }
                    }
                    if($null -eq $value){return $empty}
                    $ids=@{}
                    if($value){
                        foreach($part in $value.Split(',')){
                            $id=$part.Trim()
                            if($id -notmatch '^[1-9][0-9]{0,17}\z' -or $ids.ContainsKey($id) -or $ids.Count -ge 1024){return $empty}
                            $ids[$id]=$true
                        }
                    }
                    Add-JoinCount $ids.Count 'Evolved ActiveMods entries'
                }
            }
            pz {
                $launch=''
                $ini=Read-JoinMetadata (Resolve-CredentialConfig $p 'ProjectZomboid' ([ref]$launch))
                $active=[regex]::Matches($ini,'(?im)^[ \t]*Mods[ \t]*=([^\r\n]*)')
                if($active.Count -ne 1){return $empty}
                $ids=@{}
                foreach($part in $active[0].Groups[1].Value.Split(';')){
                    $id=$part.Trim().TrimStart('\')
                    if(!$id){continue}
                    if($id.Length -gt 128 -or $id -match '[\p{Cc}\p{Cf}]' -or $ids.Count -ge 1024){return $empty}
                    $ids[$id]=$true
                }
                Add-JoinCount $ids.Count 'Enabled mod names in the selected server INI'
            }
            hy {
                $folder='mods'
                if($p.Executable -match '^Server[\\/]HytaleServer\.jar$' -and (Test-EccLocalEntry (LocalPath "$root\Server\mods") -Directory)){
                    if(Test-EccLocalEntry "$root\mods" -Directory){return $empty}
                    $folder='Server\mods'
                }
                Measure-JoinFolder $folder '\.(?:jar|zip)$' 'Local mod archives and manifest folders' '^(?:HytaleServer\.jar|Assets\.zip)$' 'manifest.json'
            }
            spt {
                $servers=@(foreach($folder in '','SPT','SPT_Runtime'){
                    if(Test-EccLocalEntry (LocalPath "$root\$folder\SPT.Server.exe")){$folder}
                })
                if($servers.Count -eq 1){
                    Measure-JoinFolder "$($servers[0])\user\mods" '' 'Local SPT server package folders' '^(?:Fika|spt|aki|BepInEx|core)(?:$|[._-])' 'package.json'
                }
            }
            vh {Measure-JoinFolder 'BepInEx\plugins' '\.dll$' 'Top-level BepInEx plugin DLLs'}
            pw {
                foreach($folder in '~mods','LogicMods'){
                    Measure-JoinFolder "Pal\Content\Paks\$folder" '\.pak$' 'Local mod PAK files' '^(pakchunk|Pal-Windows)'
                }
            }
            sf {Measure-JoinFolder 'FactoryGame\Mods' '' 'Local mod descriptor folders' '^(SML|FactoryGame|Engine)$' '.uplugin'}
            dz {Measure-JoinFolder 'Mods' '' 'Local ModInfo folders' '^0_TFP_' 'ModInfo.xml'}
            rust {
                if($launcher -ne 'RustDedicated.exe'){return $empty}
                foreach($folder in 'oxide','carbon','umod'){Measure-JoinFolder "$folder\plugins" '\.cs$' 'Local server plugin scripts'}
            }
            terraria {
                if(!$edition -and ($launcher -match '^(?:start[-_])?tModLoader(?:Server)?\.(?:bat|cmd|dll|exe)$' -or
                    ($launcher -eq 'dotnet.exe' -and $p.LaunchArgs -match '(?:^|\s)"?tModLoader\.dll"?(?:\s|$)'))){
                    $facts.loader='tModLoader'
                    Measure-JoinFolder 'Mods' '\.tmod$' 'Local tModLoader files'
                }
            }
        }
        return $facts
    }catch{return $empty}
}

function Invoke-DesktopVerification($p,$row,$mode){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {
    if($mode -cnotin 'offline','settings','files','connection'){Fail 'Choose a verification mode.'}
    $findings=[Collections.Generic.List[object]]::new()
    $notes=[Collections.Generic.List[string]]::new()
    $discovery=@{}
    function Add-VerificationResult($severity,$action,[string]$message,[string]$reason=''){
        $finding=@{severity=$severity;action=$action;message=$message}
        if($reason){$finding.reason=$reason}
        $findings.Add($finding)
        if($severity -in 'ready','untested'){$notes.Add($message)}
    }
    # Keep the existing repair targets (for example, FolderPath opens Launcher).
    # A separate fixed role tells the host which field failed. Only labels from
    # this worker may appear here, never the contents of the field or exception.
    function Add-PathFinding($severity,$role,$kind,$label,$hint=''){
        $action=if($role -eq 'folder'){'launcher'}else{$role}
        $cause=switch($kind){
            'missing' {'was not found.'}
            'unsafe' {'failed local path validation. Use a fixed local drive without links or wildcards.'}
            'denied' {'could not be read because access was denied. Check read access for the Windows account running ECC.'}
            default {'could not be read. Check the file or folder type and close any program locking it.'}
        }
        if(!$hint){
            $hint=switch($role){
                'folder' {'Select the installed dedicated server folder in Profiles and verify again.'}
                'launcher' {'Check the launch file and required game files inside the server folder, then verify again.'}
                'java' {'Choose a compatible local java.exe in Launcher and verify again.'}
                'logs' {'Check the saved log location and verify again after startup.'}
                'config' {'Confirm the active config in Server Manager before editing or importing settings.'}
            }
        }
        Add-VerificationResult $severity $action "$label $cause $hint" "profile_$($role)_$kind"
    }
    function Complete-VerificationResult([string]$status){
        $severity='ready'
        foreach($level in 'blocked','mismatch','pending','optional'){
            if($findings.severity -contains $level){$severity=$level;break}
        }
        if(!$status){$status=if($severity -eq 'ready'){'checked'}else{'attention'}}
        if($status -in 'untested','reachable'){$severity='untested'}
        if($mode -ne 'connection'){
            if($severity -eq 'ready'){Add-VerificationResult ready verify 'No issues found in the checks performed.'}
            Add-VerificationResult untested connections 'Connection untested.'
        }
        @{status=$status;severity=$severity;message=($findings.message -join ' ');findings=$findings.ToArray();notes=$notes.ToArray();discovery=$discovery}
    }
    $route=@{RCON='Rcon';Telnet='Telnet';REST='Rest';'HTTPS API'='SatisfactoryApi'}[[string]$row.protocol]
    $address=if($route){[string]$p[$route+'Host']}
    $port=0
    if($route){[void][int]::TryParse([string]$p[$route+'Port'],[ref]$port)}
    $validRoute=$route -and $address -in '','localhost','127.0.0.1','::1' -and $port -ge 1 -and $port -le 65535 -and
        (!$row.address -or $row.address -eq $address) -and $row.remote -eq $port
    if($mode -eq 'connection'){
        # Only the saved loopback endpoint. No DNS, credentials, commands or automatic probes.
        if(!$route){
            Add-VerificationResult untested connections 'This route has no TCP endpoint. Check console output through Server Control.'
            return Complete-VerificationResult untested
        }
        if(!$validRoute){
            Add-VerificationResult mismatch connections 'Connections: save a matching loopback host and valid port before testing.'
            return Complete-VerificationResult attention
        }
        $ip=if($address -eq '::1'){[Net.IPAddress]::IPv6Loopback}else{[Net.IPAddress]::Loopback}
        $client=[Net.Sockets.TcpClient]::new($ip.AddressFamily)
        try{
            if(!$client.ConnectAsync($ip,$port).Wait(1500)){Add-VerificationResult mismatch connections 'Local connection timed out. Check the running server and port.'}
            else{
                Add-VerificationResult untested connections 'Local TCP port accepted a connection. Authentication and protocol behavior remain untested.'
                return Complete-VerificationResult reachable
            }
        }catch{Add-VerificationResult mismatch connections 'Local TCP connection failed. Check the running server and port.'}
        finally{$client.Dispose()}
        return Complete-VerificationResult attention
    }
    $credentialMissing=$false
    if($route){
        $key=if($route -eq 'SatisfactoryApi'){'SatisfactoryApiToken'}else{$route+'Password'}
        if($row.id -eq 'pw' -and $route -eq 'Rest'){$key='AdminPassword'}
        $credentialMissing=[string]::IsNullOrWhiteSpace($p[$key])
        $dependsOnRoute=($route -eq 'Rest' -and $p.SaveMethod -eq 'rest') -or
            ($route -eq 'SatisfactoryApi' -and 'SatisfactoryApi' -in $p.StopMethod,$p.SaveMethod)
        $routeSeverity=if($dependsOnRoute){'mismatch'}else{'optional'}
        $routeImpact=if($dependsOnRoute){'Configured save or stop operations may fail.'}
            elseif('stdin' -in $p.StopMethod,$p.SaveMethod){'Console input is configured separately.'}
            else{'Remote controls may be unavailable.'}
    }
    if($mode -in 'offline','settings'){
        if($row.id -eq 'pw' -and $route -eq 'Rest' -and $p.LaunchArgs -match '(?<!\S)-restapiport=(\d+)(?=\s|$)' -and [string]$p.RestPort -ne $Matches[1]){
            Add-VerificationResult mismatch connections 'The Palworld REST port differs from -restapiport. Match the launcher switch and REST settings before connecting.'
        }
        if($row.id -eq 'pw' -and $p.RestPollOnlyWhenRunning -eq $false){
            Add-VerificationResult blocked connections 'Offline REST polling is blocked because ECC cannot verify the listener owner. Enable Poll REST only while running.'
        }
        if($row.id -eq 'pw' -and $p.RestProtocol -and $p.RestProtocol -notin 'http','https'){
            Add-VerificationResult blocked connections 'Select HTTP or HTTPS. ECC will not send credentials using an unknown REST protocol.'
        }
        # Only compare switches we know are passed to the server directly.
        # Never include the complete command line, which may contain passwords.
        if($row.id -in 'pw','rust' -and $p.Executable -notmatch '\.(bat|cmd)$'){
            $switches=if($row.id -eq 'pw'){@{'-port'='port';'-players'='capacity'}}else{@{'+server.port'='port';'+server.maxplayers'='capacity'}}
            foreach($option in $switches.Keys){
                $field=$switches[$option]
                $values=[regex]::Matches([string]$p.LaunchArgs,'(?i)(?:^|\s)'+[regex]::Escape($option)+'(?:=|\s+)"?(\d{1,6})"?(?=\s|$)')
                if($values.Count -gt 1){
                    Add-VerificationResult mismatch launcher "Multiple $option switches. Keep one value in Profile Editor before sharing connection details."
                }elseif($values.Count -eq 1 -and $row[$field] -and [int]$values[0].Groups[1].Value -ne [int]$row[$field]){
                    Add-VerificationResult mismatch launcher "Profile $field is $($row[$field]) but $option requests $($values[0].Groups[1].Value). Reconcile the profile and launch arguments before starting. No settings changed."
                }
            }
        }
        # Check dormant routes too. Server Control validates all of them before launch.
        foreach($field in 'SatisfactoryApiHost','TelnetHost','RestHost','RconHost'){
            if($p[$field] -and $p[$field] -notin 'localhost','127.0.0.1','::1'){
                Add-VerificationResult blocked connections "$field prevents local startup. Review the endpoint in Server Manager."
            }
        }
        if(($p.StopMethod -notin '','stdin','processKill','processName','SatisfactoryApi' -and !($p.StopMethod -eq 'manual' -and $p.KnownGame -eq 'Ark')) -or
           $p.SaveMethod -notin '','none','stdin','rest','SatisfactoryApi'){
            Add-VerificationResult blocked shutdown 'Shutdown transport is unsupported. Review the save and stop methods.'
        }elseif($p.StopMethod -eq 'manual'){
            if($p.EnableAutoRestart){Add-VerificationResult blocked automation 'Disable automatic restart when using manual shutdown.'}
            else{Add-VerificationResult untested shutdown 'Manual ARK shutdown. Save and exit through the game, then verify it is offline. Automatic stop and restart are unavailable.'}
        }
        if($p.EditionId -in 'bed','terraria','rust','ase','asa'){
            Add-VerificationResult untested verify 'Edition checks cover local launch settings only. Confirm the actual game listener and a matching client before sharing the server. Startup output alone does not confirm a player can join.'
        }
        if($p.ProcessPriority -and ($p.ProcessPriority -isnot [string] -or $p.ProcessPriority -notin 'Default','Idle','BelowNormal','Normal','AboveNormal','High','RealTime')){
            Add-VerificationResult blocked launcher 'Select a supported process priority under Launcher, then run Verify again.'
        }else{
            try{[void](Test-ProfileSafety -Profile $p)}catch{Add-VerificationResult blocked commands 'Review unsafe profile command definitions.'}
        }
        foreach($field in $limits.Keys){
            if(!$row.ContainsKey($field) -or $field -eq 'remote'){continue}
            $min=if($field -in 'warning','idleFirst','idleEmpty','restartDelay','retries'){0}else{1}
            if([string]$row[$field] -notmatch '^[0-9]{1,10}$' -or [long]$row[$field] -lt $min -or [long]$row[$field] -gt $limits[$field]){
                $page=if($field -in 'capacity','port'){'general'}elseif($field -in 'poll','cpu','memory'){'monitor'}elseif($field -eq 'retries'){'safety'}else{'automation'}
                Add-VerificationResult mismatch $page "Enter a whole number from $min to $($limits[$field]) for $field."
            }
        }
        if($row.auto -and "$($row.restart)" -match '^[0-9]{1,10}$' -and "$($row.warning)" -match '^[0-9]{1,10}$' -and
           [long]$row.restart -gt 0 -and [long]$row.warning -le 1440 -and [long]$row.warning -ge [long]$row.restart){
            Add-VerificationResult mismatch automation 'Automation: shorten the restart warning.'
        }
        $memory=Get-EccProfileMemoryPlan $p
        if($memory.Error){Add-VerificationResult blocked launcher $memory.Error}
        elseif($memory.Mode -eq 'Unsupported' -and ($p.MinRamGB -or $p.MaxRamGB) -and
               !($p.Executable -match '\.bat$' -and $p.EccDesktop.launch -eq 'Managed copy')){
            Add-VerificationResult mismatch launcher 'This launcher cannot apply the saved Java heap. Clear the RAM fields or choose a supported launcher.'
        }
        if(!$p.FolderPath){Add-PathFinding blocked folder missing 'Server folder'}
        elseif(!$p.Executable){Add-PathFinding blocked launcher missing 'Launch file'}
        if($p.LaunchArgs -match '\\\\|[\x00\r\n]' -or ([regex]::Matches([string]$p.LaunchArgs,'"').Count % 2)){Add-VerificationResult blocked launcher 'Launcher: review quoting, network paths and line breaks.'}
        if($route){
            if(!$validRoute){Add-VerificationResult mismatch connections 'Connections: check loopback address and port.'}
        }elseif($row.protocol -and $row.protocol -notin 'Console','Disabled'){Add-VerificationResult mismatch connections 'Connections: unsupported command route.'}
    }
    $credentialReviewed=$false
    if($mode -in 'offline','files'){
        . "$PSScriptRoot\Credentials.ps1"
        . "$PSScriptRoot\ProfileDiscovery.ps1"
        $folderIssue=if(!$p.FolderPath){'missing'}else{
            try{
                $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$p.FolderPath))
                if($folder.Length -le 3){'unsafe'}
                elseif(!(Test-EccLocalEntry $folder -Directory)){'missing'}
            }catch{Get-EccLocalFailureKind $_.Exception}
        }
        if($folderIssue){
            if($p.FolderPath -or $mode -eq 'files'){Add-PathFinding blocked folder $folderIssue 'Server folder'}
        }
        else{
            try{$discovery=Find-DesktopProfileResources -Profile $p}
            catch{$discovery=@{};Add-VerificationResult untested files 'Automatic discovery was incomplete. Review the saved paths.'}
            # Stable order also makes the first blocked path deterministic if
            # both the selected launcher and its supporting files are missing.
            $targets=[ordered]@{}
            $exe=[string]$p.Executable
            if($exe -notin 'java','java.exe'){
                if($exe -notmatch '\.(exe|bat|jar|lnk)$'){Add-VerificationResult blocked launcher 'Select a supported EXE, BAT, JAR or shortcut.' 'profile_launcher_unsafe'}
                elseif($exe -notmatch '\.jar$'){$targets['Launch file']=$exe}
            }
            if($exe -in 'java','java.exe' -or $exe -match '\.jar$'){
                # Discovery deliberately skips archive folders. Resolve the actual
                # launch selection there too, without trusting a pack suggestion.
                if(!$discovery.javaSource){
                    $runtime=Get-EccLaunchJava $p
                    if($runtime){
                        $discovery.java=$runtime.path
                        $discovery.javaSource=$runtime.source
                        $discovery.javaIssue=$runtime.issue
                        $discovery.javaOnPath=$runtime.source -eq 'PATH'
                    }
                }
                if($discovery.javaIssue -or !$discovery.java -or $discovery.javaSource -notin 'selected','PATH','JAVA_HOME'){
                    if($discovery.javaSource -eq 'selected'){
                        Add-PathFinding blocked java $discovery.javaIssue 'Selected Java executable' 'Correct the saved java.exe in Launcher, or clear it to use PATH or JAVA_HOME. Run Verify again.'
                    }elseif($discovery.java){
                        Add-VerificationResult blocked java 'Java is missing from PATH and JAVA_HOME. Review the detected runtime and select a trusted java.exe in Launcher, then run Verify again.' 'profile_java_review_missing'
                    }else{
                        Add-VerificationResult blocked java 'ECC found no usable java.exe on PATH or under JAVA_HOME. Install compatible Java or select its java.exe in Launcher. Restart ECC after changing the environment and run Verify again.' 'profile_java_auto_missing'
                    }
                }
                $working=Get-EccJavaWorkingDirectory $p
                if($working.issue){
                    Add-PathFinding blocked launcher $working.issue 'Java working directory' 'Correct the working directory under Launcher and run Verify again.'
                }else{
                    $jar=Get-EccLaunchJar $p
                    if($jar.issue){
                        Add-PathFinding blocked launcher $jar.issue 'Java archive' 'Check the selected JAR and its path from the working directory. Use only one entry point.'
                    }elseif(!$jar){Add-VerificationResult untested launcher 'No -jar argument. Check the Java entry point manually.'}
                    if($row.id -eq 'hy'){
                        $assets=Get-EccHytaleAssets $p
                        if($assets.issue){Add-PathFinding blocked launcher $assets.issue 'Hytale assets' 'Check the assets path from the Java working directory.'}
                    }
                }
            }
            elseif($row.id -eq 'hy'){
                if($exe -notmatch '\.jar$' -and !$targets['Java archive']){$targets['HytaleServer.jar']='HytaleServer.jar'}
                $targets['Hytale assets']=if($p.AssetFile){$p.AssetFile}elseif($p.LaunchArgs -match '(?:^|\s)--assets(?:\s+|=)("[^"]+"|\S+)'){$Matches[1].Trim('"')}else{'Assets.zip'}
            }
            if($row.id -eq 'spt'){
                # Join and Verify inspect the same active backend. A loopback
                # bind is normal for solo play and is not a startup error.
                if(!(Test-Path Function:Read-SptJoinConfig)){
                    Add-VerificationResult untested config 'SPT http.json check unavailable here. Run Verify from Profiles.'
                }else{
                    try{
                        $http=Read-SptJoinConfig $p
                        if($http.localOnly){
                            Add-VerificationResult untested config 'SPT http.json allows local connections only. Keep loopback for solo play. Review the bind address (ip) before LAN use.'
                        }elseif(!$http.ip){
                            Add-VerificationResult untested config 'SPT http.json specifies the API port only. Confirm the bind address (ip) before LAN use.'
                        }else{
                            Add-VerificationResult untested config 'SPT http.json contains an API port and bind address. Check player access separately with the multiplayer mod.'
                        }
                    }catch{
                        $reason=$_.Exception.Data['profileReason']
                        if($reason -eq 'profile_join_config_invalid'){
                            Add-VerificationResult blocked config 'Invalid SPT http.json. Check JSON syntax, the bind address (ip) and API port (1-65535), then run Verify again.' 'profile_spt_http_invalid'
                        }elseif($reason -eq 'profile_join_config_missing'){
                            if($row.waiting){
                                Add-VerificationResult pending config 'SPT http.json is missing. Check whether first launch must generate it, then verify again.'
                            }else{
                                Add-VerificationResult mismatch config 'SPT http.json was not found. Check the selected server and config folder, then verify again after first launch.'
                            }
                        }else{
                            $kind=if($reason -match '_(unsafe|denied)$'){$Matches[1]}else{'unreadable'}
                            Add-PathFinding blocked config $kind 'SPT http.json' 'Check the active server settings and verify again.'
                        }
                    }
                }
                $fika=if($folder -notmatch '%'){(Get-EccFikaInstallation $p).Status}else{'Unknown'}
                if($fika -ne 'Detected'){
                    if($p.EnableFikaHeadlessManager){Add-VerificationResult optional files 'Optional Fika manager unavailable. Check installation or disable Fika auto-start.'}
                    else{Add-VerificationResult untested files 'Optional Fika manager unavailable. Auto-start is off.'}
                }
            }
            foreach($label in $targets.Keys){
                try{
                    $file=LocalPath ([IO.Path]::Combine($folder,$targets[$label]))
                    if(!$file.StartsWith($folder.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)){
                        Add-PathFinding blocked launcher unsafe $label 'Select a file inside the server folder.'
                        continue
                    }
                    if(!(Test-EccLocalEntry $file)){Add-PathFinding blocked launcher missing $label;continue}
                    $stream=[IO.File]::Open($file,'Open','Read','ReadWrite')
                    try{if(!$stream.Length){Add-VerificationResult blocked launcher "$label is empty. Check the installed server files and verify again." 'profile_launcher_unreadable'}}finally{$stream.Dispose()}
                }catch{Add-PathFinding blocked launcher (Get-EccLocalFailureKind $_.Exception) $label}
            }
            if($p.KnownGame -eq 'ProjectZomboid' -and $p.EccDesktop.launch -ne 'Managed copy'){
                . "$PSScriptRoot\ManagedLauncher.ps1"
                try{Assert-DesktopPzLaunch -Profile ($p.Clone())}
                catch{Add-VerificationResult blocked launcher 'Check the Project Zomboid server BAT and heap bounds. Clear both RAM fields to use vendor defaults or choose a supported server BAT.'}
            }
            if($p.KnownGame -ne 'ProjectZomboid' -and ($exe -match '\.bat$' -or $p.KnownGame -in '7DaysToDie','Valheim')){
                . "$PSScriptRoot\ManagedLauncher.ps1"
                try{Assert-DesktopSpecialLaunch -Profile ($p.Clone())}
                catch [IO.InvalidDataException]{Add-VerificationResult blocked launcher $_.Exception.Message}
                catch{Add-VerificationResult blocked launcher 'Review the vendor launcher, active configuration and server arguments before starting.'}
            }
            if($exe -match '\.bat$'){
                . "$PSScriptRoot\ManagedLauncher.ps1"
                $managed=$p.EccDesktop.launch -eq 'Managed copy'
                try{
                    $plan=Invoke-DesktopLauncher -Profile $p -Operation inspect
                    if($managed -and $plan.state -ne 'Ready'){Add-VerificationResult blocked launcher $plan.message}
                    elseif(!$managed -and $p.LaunchArgs -and $plan.argumentForwarding -ne 'all'){
                        $forwarding=if($plan.argumentForwarding -eq 'unknown'){'untested'}else{'mismatch'}
                        Add-VerificationResult $forwarding launcher $plan.argumentMessage
                    }
                }catch{
                    if($managed){Add-VerificationResult blocked launcher 'Unable to verify the managed copy.'}
                    else{Add-VerificationResult untested launcher 'Original batch parameter forwarding could not be checked.'}
                }
            }
            foreach($rootField in 'ConfigRoot','ServerLogRoot','ServerLogPath'){
                if(!$p[$rootField]){continue}
                $action=if($rootField -eq 'ConfigRoot'){'config'}else{'logs'}
                try{
                    $raw=[Environment]::ExpandEnvironmentVariables([string]$p[$rootField])
                    if($rootField -eq 'ServerLogPath' -and $p.LogStrategy -eq 'NewestFile' -and $raw -match '[*?]'){
                        # Server Control reads a wildcard as a directory and log pattern.
                        $raw=[IO.Path]::GetDirectoryName($raw)
                        if(!$raw){continue}
                    }
                    $location=LocalPath ([IO.Path]::Combine($folder,$raw))
                }
                catch{
                    $severity=if($action -eq 'logs'){'blocked'}else{'mismatch'}
                    Add-PathFinding $severity $action (Get-EccLocalFailureKind $_.Exception) $rootField
                    continue
                }
                $isFile=$rootField -eq 'ServerLogPath' -and $raw -notmatch '[*?]' -and $p.ServerLogPath -notmatch '[*?]'
                try{
                    if($isFile){
                        $stream=[IO.File]::Open($location,'Open','Read','ReadWrite,Delete')
                        $stream.Dispose()
                    }else{[void]([IO.Directory]::EnumerateFileSystemEntries($location)|Select-Object -First 1)}
                }catch{
                    $kind=Get-EccLocalFailureKind $_.Exception
                    if($discovery[$rootField] -and $discovery[$rootField] -ne $location){
                        Add-PathFinding mismatch $action $kind $rootField 'Review the detected alternative before switching.'
                    }elseif($kind -eq 'missing'){
                        Add-PathFinding pending $action missing $rootField 'Check the path or verify again after first launch.'
                    }else{Add-PathFinding mismatch $action $kind $rootField}
                }
            }
            $configMissing=$false
            $parsingConfig=$false
            try{
                $config=if($row.id -in 'dz','pz'){Resolve-CredentialConfig $p $p.KnownGame}
                    elseif($row.config){LocalPath ([IO.Path]::Combine($folder,$row.config))}
                    elseif($row.id -in 'mc','pw'){Resolve-CredentialConfig $p $p.KnownGame}
                $present=$config -and (Test-EccLocalEntry $config)
                if(!$present -and $discovery.config -and $row.id -notin 'dz','pz'){
                    if($row.config){Add-PathFinding mismatch config missing 'Selected config' 'Review the detected config before switching.'}
                    else{
                        $config=LocalPath ([IO.Path]::Combine($folder,$discovery.config))
                        $present=Test-EccLocalEntry $config
                        Add-VerificationResult untested config 'Checking a detected config. Confirm this is the file used by the server.'
                    }
                }
                if(!$config){Add-VerificationResult untested config 'No config selected. Syntax untested.'}
                elseif(!$present){
                    $configMissing=$true
                    if(!$discovery.config -or $row.id -in 'dz','pz'){
                        $severity=if($row.id -in 'mc','pz','pw','sf','hy' -or $row.waiting){'pending'}else{'mismatch'}
                        Add-PathFinding $severity config missing 'Game config' 'Check the selected path and verify again after first launch.'
                    }
                }else{
                    $text=[Ecc.ConfigFiles]::Read($config,$null).Text
                    # JSON parser errors can quote the actual document. Keep the
                    # phase of failure, never the parser's original error text.
                    $parsingConfig=$true
                    switch([IO.Path]::GetExtension($config)){
                        '.xml' {
                            $reader=[Xml.XmlReader]::Create([IO.StringReader]::new($text),[Xml.XmlReaderSettings]@{DtdProcessing='Prohibit';XmlResolver=$null})
                            try{while($reader.Read()){}}finally{$reader.Dispose()}
                        }
                        '.json' {if(!$text.Trim()){throw 'Empty'}; $null=ConvertFrom-Json -InputObject $text -ErrorAction Stop}
                        default {Add-VerificationResult untested config 'Config readable. Full syntax untested for this format.'}
                    }
                }
            }catch [Xml.XmlException]{
                Add-VerificationResult mismatch config "Config Editor: invalid XML at line $($_.Exception.LineNumber). Review the syntax before importing settings." 'profile_config_invalid'
            }catch{
                if($parsingConfig){Add-VerificationResult mismatch config 'The config could not be parsed. Review the syntax in Config Editor before importing settings.' 'profile_config_invalid'}
                elseif($row.id -in 'dz','pz' -and $_.Exception -is [IO.InvalidDataException]){
                    Add-VerificationResult blocked config 'Check Config path, ConfigRoot, Launcher arguments and BAT forwarding. Confirm one active config before syncing credentials.' 'profile_config_unsafe'
                }
                else{Add-PathFinding mismatch config (Get-EccLocalFailureKind $_.Exception) 'Game config'}
            }
            if($route){
                try{
                    $detail=Invoke-DesktopCredentials $p @{mode='inspect';protocol=$row.protocol}
                    $credentialReviewed=$true
                    # A pending first launch survives restarts in the profile. Inspect
                    # only. A generated file is never permission to import a secret.
                    if($row.waiting -and $detail.fileReady){
                        if($detail.status -eq 'ready'){
                            Add-VerificationResult pending import 'Server config found. Review the command port, then use Rescan & import to finish first-run setup. No connection tested.'
                        }elseif($detail.status -in 'missing','disabled'){
                            Add-VerificationResult pending credentials 'Server config found. Review the command port and apply a credential after shutdown. No settings changed.'
                        }
                    }
                    switch($detail.status){
                        'missing' {Add-VerificationResult $routeSeverity credentials "$route needs a server credential or valid port. $routeImpact"}
                        'disabled' {Add-VerificationResult $routeSeverity credentials "$route is disabled in the server config. $routeImpact"}
                        'mismatch' {Add-VerificationResult mismatch import "$route settings differ. Review before importing the server credential and port into ECC."}
                        'waiting' {
                            if(!$configMissing){Add-VerificationResult pending credentials $detail.message}
                        }
                        'profile' {
                            if($credentialMissing){Add-VerificationResult $routeSeverity credentials "$route needs a saved credential. $routeImpact"}
                            else{Add-VerificationResult untested credentials $detail.message}
                        }
                    }
                }catch{
                    $credentialReviewed=$true
                    Add-VerificationResult $routeSeverity credentials "Unable to inspect the $route server config. $routeImpact"
                }
            }
        }
    }
    if(!$credentialReviewed -and $credentialMissing){
        Add-VerificationResult $routeSeverity credentials "$route needs a saved credential. $routeImpact"
    }
    return Complete-VerificationResult
    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopVerification' $eccSpan $eccFailed}
    }
}
