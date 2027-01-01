[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root)
# Single-use desktop worker. The UI supplies a saved identity, never a path,
# executable, downloader URL or arbitrary PowerShell action.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1" -PortableRoot $Root
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
$script:toolReason=$null
$script:toolExit=$null
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
$clock=[Diagnostics.Stopwatch]::StartNew()
function Refuse([string]$reason){throw [IO.InvalidDataException]::new($reason)}
function Local([string]$candidate){
    $candidate=[Environment]::ExpandEnvironmentVariables($candidate)
    if($candidate -notmatch '^[a-z]:[\\/]' -or $candidate.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($candidate.Substring(0,1)).DriveType -ne 'Fixed'){Refuse 'Choose a saved folder on a local fixed drive.'}
    $full=[IO.Path]::GetFullPath($candidate).TrimEnd('\','/')
    if($full.Length -le 3){Refuse 'Choose a specific game folder.'}
    $current=$full.Substring(0,3)
    foreach($part in $full.Substring(3).Split('\')){
        $current=[IO.Path]::Combine($current,$part)
        try{$flags=[IO.File]::GetAttributes($current)}
        catch [IO.FileNotFoundException]{break}
        catch [IO.DirectoryNotFoundException]{break}
        if($flags -band [IO.FileAttributes]::ReparsePoint){Refuse 'Game tools cannot follow links or junctions.'}
    }
    $full
}
function Lookup {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $found=$null
    foreach($item in [IO.DirectoryInfo]::new($profiles).EnumerateFiles('*.json')){
        if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        $source=[Ecc.ConfigFiles]::Read($item.FullName,$null)
        $obj=ConvertFrom-Json -InputObject $source.Text
        if($obj.Prefix -ne $prefix){continue}
        if($found -or $source.Hash -cne $request.profileRevision){Refuse 'Profile changed. Reload ECC before using game tools.'}
        $found=@{profile=(ConvertTo-Hashtable $obj);name=$item.Name;hash=$source.Hash}
    }
    if(!$found){Refuse 'The saved game profile no longer exists.'}
    $found

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Lookup' $eccSpan $eccFailed}
    }
}
function Assert-LocalModOwners([string]$Target,$Owners,[switch]$ImportSource){
    # The host reserves startup and supplies profile identifiers, never paths.
    # A second server can use the same install, or a nested loader directory.
    $pending=@{}
    foreach($key in $Owners){
        if($key -isnot [string] -or $key -notmatch '^[A-Z0-9_-]{1,32}$' -or $key -eq $prefix){
            Refuse 'Stop the selected server and finish any recovery before changing mods.'
        }
        $pending[$key]=$true
    }
    foreach($file in [IO.DirectoryInfo]::new($profiles).EnumerateFiles('*.json')){
        if($file.Attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Resolve linked profiles before changing mods.'}
        $row=ConvertFrom-Json -InputObject ([Ecc.ConfigFiles]::Read($file.FullName,$null)).Text
        # A stopped profile still owns its files. Importing a local download
        # must also exclude the selected profile's own server and cache.
        if(!$ImportSource -and $row.Prefix -eq $prefix){continue}
        $base=Local $row.FolderPath
        $used=@($base)
        # Distinct launcher folders can still share an SPT client or a Zomboid cache.
        if($row.KnownGame -eq 'SPT' -and [IO.Path]::GetFileName($base) -in 'SPT','SPT_Runtime'){
            $client=[IO.Path]::GetDirectoryName($base)
            if([IO.File]::Exists((Local "$client\EscapeFromTarkov.exe"))){$used+=$client}
        }
        if($row.KnownGame -eq 'ProjectZomboid'){
            if($row.LaunchArgs -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
                $used+=Local ([IO.Path]::Combine($base,($Matches[1]+$Matches[2])))
            }elseif(!$row.EccDesktop.config -and !$row.ConfigRoot -and !$row.ConfigRoots){
                $used+=Local "$env:USERPROFILE\Zomboid"
            }
            if($row.EccDesktop.config -match '\.ini$'){$used+=Local ([IO.Path]::Combine($base,$row.EccDesktop.config))}
            foreach($dir in @($row.ConfigRoot)+@($row.ConfigRoots)){if($dir){$used+=Local $dir}}
        }
        foreach($other in $used){
            if(($Target+'\').StartsWith($other+'\',[StringComparison]::OrdinalIgnoreCase) -or
               ($other+'\').StartsWith($Target+'\',[StringComparison]::OrdinalIgnoreCase)){
                if($ImportSource){Refuse 'Select an original download separate from all saved server folders.'}
                if($pending.ContainsKey([string]$row.Prefix)){Refuse 'Another active profile uses this server folder. Review shared paths before changing mods.'}
                Refuse 'Another saved profile uses this server folder. Resolve shared paths before changing mods.'
            }
        }
        $pending.Remove($row.Prefix)
    }
    if($pending.Count){Refuse 'An active profile could not be verified. Refresh server status before changing mods.'}
}
# Read-only Inspect extension. Never resolve a provider, run a launcher or
# return raw profile arguments, INI lines, world names or file paths.
function Read-EditionText($State,[string]$Path){
    $file=LocalPath $Path
    if(![IO.File]::Exists($file)){return}
    $size=[IO.FileInfo]::new($file).Length
    $State.bytes+=$size
    if($size -gt 1MB -or $State.bytes -gt 16MB){Refuse 'Local mod metadata exceeds the inspection limit.'}
    if(!$size){return ''}
    try{
        $bytes=Read-EccModBytes $file 1MB
        return [Text.UTF8Encoding]::new($false,$true).GetString($bytes).TrimStart([char]0xfeff)
    }catch{Refuse 'Cannot safely read local mod metadata. Check file access, links and UTF-8 encoding.'}
}
function Get-BedrockPackKey($Id,$Version){
    $uuid=[guid]::Empty
    if($Id -isnot [string] -or ![guid]::TryParseExact($Id,'D',[ref]$uuid) -or $uuid -eq [guid]::Empty){return}
    if($Version -is [array] -and $Version.Count -eq 3){
        foreach($n in $Version){if(($n -isnot [int] -and $n -isnot [long]) -or $n -lt 0 -or $n -gt 65535){return}}
        $Version=$Version -join '.'
    }elseif($Version -isnot [string] -or $Version -notmatch '^[0-9]{1,5}\.[0-9]{1,5}\.[0-9]{1,5}\z'){return}
    return "$uuid/$Version"
}
# Local inventory is private worker state. Only leaf labels, categories and
# opaque selection tokens go to the UI. Never hash a whole server or save root.
function Get-EccLocalModDigest([string]$Path,$Budget,$Traits){
    if(!$Budget){$Budget=@{bytes=0L;nodes=0}}
    if(!$Traits){$Traits=@{}}
    if($Path -match '%|(^|[\\/])\.{1,2}([\\/]|$)|[\p{Cc}\p{Cf}]'){Refuse 'Unsafe local mod path.'}
    $start=Local $Path
    $null=Resolve-EccModRelativePath ([IO.Path]::GetFileName($start))
    $pending=[Collections.Generic.Stack[string]]::new()
    $records=[Collections.Generic.List[string]]::new()
    $names=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $pending.Push($start)
    $size=0L
    $sha=[Security.Cryptography.SHA256]::Create()
    try{
        while($pending.Count){
            if(++$Budget.nodes -gt 60000 -or $records.Count -ge 8192){Refuse 'Local mod inventory entry limit reached.'}
            $current=$pending.Pop()
            $relative=$current.Substring($start.Length).TrimStart('\')
            if($relative){
                $null=Resolve-EccModRelativePath $relative
                if(!$names.Add($relative) -or $relative -match '[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]'){Refuse 'Ambiguous local mod file name.'}
                if($relative -match '(^|\\)(saves?|saved|savegames?|worlds?|players?|profiles?|backups?|universe|playerdata|serverconfig|\.env|libraries|versions)(\\|$)|\.(sav|wld|plr|fwl|db|db-wal|exe|sys|lnk|url|bat|cmd|ps1|vbs|msi|scr|pfx|pem|key)$|(^|\\)(server\.properties|server\.jar|HytaleServer\.jar|Assets\.zip|level\.dat|ops\.json|whitelist\.json)$'){
                    Refuse 'A mod folder contains protected data or another application.'
                }
            }
            $flags=[IO.File]::GetAttributes($current)
            if($flags -band ([IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Device)){Refuse 'Cannot review linked mod content.'}
            $directory=[bool]($flags -band [IO.FileAttributes]::Directory)
            if(!$relative){$isDirectory=$directory}
            if($directory){
                $records.Add('D|'+$relative)
                foreach($child in [IO.Directory]::EnumerateFileSystemEntries($current)){
                    if($records.Count+$pending.Count -ge 8192){Refuse 'Mod folder exceeds the local file count limit.'}
                    $pending.Push($child)
                }
                continue
            }
            $stream=[IO.File]::OpenRead($current)
            try{
                [Ecc.ModStageIO]::EnsureRegular($stream)
                $size+=$stream.Length
                $Budget.bytes+=$stream.Length
                if($size -gt 2GB -or $Budget.bytes -gt 8GB){Refuse 'Local mod inventory byte limit reached.'}
                $hash=[BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','')
            }finally{$stream.Dispose()}
            if(!$relative){return @{hash=$hash;size=$size;isDirectory=$false}}
            $records.Add("F|$relative|$hash")
            if($relative -match '\.dll$'){$Traits.dll=$true}
            if($relative -match '^(?:mods\\)?[^\\]+\.jar$'){$Traits.jars=[int]$Traits.jars+1}
            if($relative -match '^(?:mods\\[^\\]+\\)?(?:[0-9]+(?:\.[0-9]+)*\\)?mod\.info$'){$Traits.zomboid=[int]$Traits.zomboid+1}
            if($relative -match '^(?:[^\\]+\\)?ModInfo\.xml$'){$Traits.seven=[int]$Traits.seven+1}
            if($relative -match '(^|\\)(spt-core|spt-prepatch|fika|bepinex|spt\.server|0_TFP_|core\.dll)([._-]|$)'){$Traits.protected=$true}
            if($relative -match '^(manifest\.json|package\.json|modinfo\.xml|pack\.mcmeta|info\.json|mod\.info|scripts\\main\.lua|dlls\\main\.dll|[^\\]+\.uplugin)$'){
                $Traits[[IO.Path]::GetExtension($relative)]=$true
                $Traits[$relative]=$true
            }
        }
        $records.Sort([StringComparer]::Ordinal)
        $hash=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($records -join [char]10)))).Replace('-','')
        return @{hash=$hash;size=$size;isDirectory=$isDirectory}
    }finally{$sha.Dispose()}
}

function Get-EccLocalModInventory($Policy,$Profile,[string]$Folder){
    $Folder=Local $Folder
    $application=Local $Policy.EccRoot
    if($Folder -eq $application -or $application.StartsWith("$Folder\",[StringComparison]::OrdinalIgnoreCase) -or
       ($Folder.StartsWith("$application\",[StringComparison]::OrdinalIgnoreCase) -and
        $Folder.Substring($application.Length+1) -notmatch '^(Games|Servers)\\[^\\]+')){
        Refuse 'Choose a dedicated game installation outside ECC application files.'
    }
    $gameName=if($Policy.Game){$Policy.Game}else{$Profile.KnownGame}
    $roots=[Collections.Generic.List[object]]::new()
    $items=[Collections.Generic.List[object]]::new()
    $issues=[Collections.Generic.List[string]]::new()
    $budget=@{bytes=0L;nodes=0}
    $handled=@{}
    $layouts=@{}
    $skipped=0
    $visited=0
    function Add-LocalModRoot([string]$relative,[string]$category,[string]$group,[string]$layout,[bool]$manageable=$true){
        $path=Local "$Folder\$relative"
        if(!$path.StartsWith("$Folder\",[StringComparison]::OrdinalIgnoreCase) -or $layouts.ContainsKey($path)){Refuse 'Overlapping or unsafe mod roots.'}
        $layouts[$path]=$layout
        $roots.Add(@{path=$path;category=$category;group=$group;manageable=$manageable})
    }
    function Test-LocalMarker([string]$relative){
        [IO.File]::Exists((Local "$Folder\$relative"))
    }
    $scopeRoot=$Folder
    switch($gameName){
        Minecraft {
            if($Profile.EditionId -eq 'bed' -or (Test-LocalMarker 'bedrock_server.exe')){Refuse 'Use the Bedrock pack inventory for this installation.'}
            $standalone=[IO.Path]::GetFileName($Folder) -notmatch '^server[-_ ]+pack[-_ ]+'
            foreach($marker in 'manifest.json','minecraftinstance.json','modrinth.index.json','pack.toml','server-setup-config.yaml','ECC-Pack.json','variables.txt'){
                if(Test-LocalMarker $marker){$standalone=$false}
            }
            if(!$standalone){$issues.Add('Java pack markers found. Use the server pack update or recovery view to keep the installation together.')}
            Add-LocalModRoot 'mods' Mod 'Java mods' Java $standalone
            Add-LocalModRoot 'plugins' Plugin 'Java plugins' Java $standalone
            Add-LocalModRoot 'resourcepacks' Pack 'Java resource packs' Resource $standalone
            Add-LocalModRoot 'ECC-ServerPacks' Pack 'ECC server packs' Pack $false
        }
        Hytale {
            Add-LocalModRoot 'mods' Mod 'Hytale mods' Hytale
            if($Profile.Executable -match '^Server[\\/]HytaleServer\.jar$'){
                Add-LocalModRoot 'Server\mods' Mod 'Hytale Server mods' Hytale
                if([IO.Directory]::Exists($roots[0].path) -and [IO.Directory]::Exists($roots[1].path)){
                    foreach($r in $roots){$r.manageable=$false}
                    $issues.Add('Two Hytale mod folders found. Confirm the server working folder before changing files.')
                }
            }
            Add-LocalModRoot 'ECC-ServerPacks' Pack 'ECC server packs' Pack $false
        }
        SPT {
            $servers=@(foreach($dir in '','SPT','SPT_Runtime'){
                if(Test-LocalMarker ([IO.Path]::Combine($dir,'SPT.Server.exe'))){$dir}
            })
            if($servers.Count -ne 1){Refuse 'Choose a single SPT server installation before reviewing mods.'}
            $scopeRoot=Local ([IO.Path]::Combine($Folder,$servers[0]))
            Add-LocalModRoot ([IO.Path]::Combine($servers[0],'user\mods')) Mod 'SPT server mods' Spt
            if((Test-LocalMarker 'EscapeFromTarkov.exe') -and (Test-LocalMarker 'BepInEx\plugins\spt\spt-core.dll')){
                Add-LocalModRoot 'BepInEx\plugins' Plugin 'SPT client plugins' Bep
            }
        }
        ProjectZomboid {
            Add-LocalModRoot 'mods' Mod 'Zomboid local mods' Zomboid
            Add-LocalModRoot 'steamapps\workshop\content\108600' Pack 'Steam Workshop' Workshop $false
            $issues.Add('Use the Zomboid Workshop view to review subscriptions, other cache locations and the active server INI.')
        }
        Valheim {Add-LocalModRoot 'BepInEx\plugins' Plugin 'BepInEx plugins' Bep}
        Palworld {
            Add-LocalModRoot 'Mods\Workshop' Pack 'Palworld Workshop' PalWorkshop $false
            Add-LocalModRoot 'Pal\Content\Paks\~mods' Mod 'Palworld PAK mods' Pak
            Add-LocalModRoot 'Pal\Content\Paks\LogicMods' Mod 'Palworld logic mods' Pak
            Add-LocalModRoot 'Pal\Binaries\Win64\Mods' Mod 'UE4SS mods' UE
            Add-LocalModRoot 'Pal\Binaries\Win64\ue4ss\Mods' Mod 'UE4SS nested mods' UE
            $issues.Add('Workshop activation depends on PalModSettings.ini. Check custom paths and UE4SS load order separately.')
        }
        7DaysToDie {Add-LocalModRoot 'Mods' Mod '7 Days to Die mods' Seven}
        Satisfactory {Add-LocalModRoot 'FactoryGame\Mods' Mod 'Satisfactory mods' Factory}
        Rust {
            foreach($loader in 'oxide','carbon','umod'){Add-LocalModRoot "$loader\plugins" Plugin "$loader plugins" Rust}
        }
        Terraria {
            $entry=[IO.Path]::GetFileName([string]$Profile.Executable)
            if($entry -notmatch '^(?:start[-_])?tModLoader(?:Server)?\.(?:bat|cmd|dll|exe)$' -and
               !($entry -eq 'dotnet.exe' -and $Profile.LaunchArgs -match '(?:^|\s)"?tModLoader\.dll"?(?:\s|$)')){
                $issues.Add('Vanilla Terraria has no tModLoader mod folder. Select a verified tModLoader server profile to inspect mods.')
                break
            }
            Add-LocalModRoot 'Mods' Mod 'tModLoader' Tmod
            $issues.Add('Only the server-local Mods folder is reviewed. Check modpath, enabled.json and Workshop subscriptions separately.')
        }
        default {Refuse 'No supported local mod layout for this profile.'}
    }
    # Read authenticated provider history without creating its lock on List.
    # Never adopt a loader-managed, previously installed or interrupted entry.
    if($gameName -in 'Minecraft','Hytale','SPT','ProjectZomboid'){
        $store=Get-EccModStore $Policy.EccRoot $Policy.Prefix $Policy.Revision
        $history=Read-EccModIndex $store
        $scopes=@{}
        foreach($base in $Folder,$scopeRoot){$scopes[(Get-EccModScope $Policy.EccRoot $base)]=$base}
        $receiptBytes=0L
        foreach($record in $history.Rows){
            if(!$scopes.ContainsKey($record.Scope) -or $record.Status -notin 'Installed','Interrupted'){continue}
            if($record.Status -eq 'Interrupted'){Refuse 'Complete interrupted mod recovery before changing local files.'}
            if($record.Kind -in 'MinecraftPack','HytalePack'){
                if($record.PackId -like 'active-*'){
                    if($record.Kind -eq 'HytalePack'){
                        $packMods=Get-EccHytalePackMods $store $record $record.PackId $record.Scope
                        foreach($rel in $packMods.Keys){$handled["$Folder\$rel"]=$true}
                    }else{
                        foreach($r in $roots){$r.manageable=$false}
                    }
                }
                if(!$issues.Contains('ECC server packs are protected. Use the pack update or recovery view.')){$issues.Add('ECC server packs are protected. Use the pack update or recovery view.')}
                continue
            }
            if($record.Id -notmatch '^[0-9a-f]{32}\z'){Refuse 'Invalid provider mod history.'}
            $bytes=Read-EccModBytes "$(Get-EccModReceiptFolder $store $record.Id)\receipt.json" 16MB
            $receiptBytes+=$bytes.Length
            if($receiptBytes -gt 32MB){Refuse 'Too many provider receipts to review safely.'}
            $sha=[Security.Cryptography.SHA256]::Create()
            try{$digest=[BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')}finally{$sha.Dispose()}
            if($digest -cne $record.ReceiptHash){Refuse 'Provider mod receipt changed. Review recovery history.'}
            $receipt=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes))
            $destination=Get-EccModTarget $Policy.EccRoot $scopes[$record.Scope] $record.Kind $record.PackId
            foreach($file in $receipt.Files){
                if($file.After){$handled[$destination+'\'+$file.Path.Split('\')[0]]=$true}
            }
        }
    }
    foreach($r in $roots){
        if(!(Test-EccLocalEntry $r.path -Directory)){continue}
        $layout=$layouts[$r.path]
        foreach($entry in [IO.DirectoryInfo]::new($r.path).EnumerateFileSystemInfos()){
            if(++$visited -gt 8192 -or $items.Count -ge 2048){Refuse 'Too many items in the local mod folders.'}
            $leaf=$entry.Name
            if($leaf -match '^\.|^ECC[-_.]|^(?:core|config|configs|universe|patchers|backups?|saves?|saved|savegames?|worlds?|players?|profiles?|playerdata|serverconfig|cache|logs|libraries|versions)$|^(?:server|HytaleServer|minecraft_server.*)\.jar$|^Assets\.zip$'){continue}
            if($gameName -eq 'SPT' -and $leaf -match '^(?:Fika|spt|aki|BepInEx|core)(?:$|[._-])'){continue}
            if($layout -eq 'Seven' -and $leaf -match '^0_TFP_'){continue}
            if($layout -eq 'Factory' -and $leaf -in 'SML','FactoryGame','Engine'){continue}
            if($layout -eq 'UE' -and $leaf -match '^(shared|GameSettings|BPModLoaderMod|BPML_GenericFunctions|ConsoleEnablerMod|ConsoleCommandsMod|Keybinds|CheatManagerEnablerMod|SplitScreenMod|LineTraceMod|ActorDumperMod|DebuggingMod|jsbLuaProfilerMod|ProfilerMod)$'){continue}
            if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){$skipped++;continue}
            $dir=$entry -is [IO.DirectoryInfo]
            if(!$dir -and $leaf -notmatch '\.(jar|zip|dll|cs|tmod|pak|mrpack)(\.disabled)?$'){continue}
            if($dir -and $layout -eq 'Rust'){continue}
            $traits=@{}
            try{$info=Get-EccLocalModDigest $entry.FullName $budget $traits}
            catch{
                if($budget.bytes -gt 8GB -or $budget.nodes -gt 60000){Refuse 'Local inventory exceeds 8 GiB or 60,000 entries. Review smaller groups.'}
                $skipped++
                continue
            }
            if(!$info.size -or $traits.protected){$skipped++;continue}
            $known=switch($layout){
                Java {if($dir){$traits.jars -ge 2}else{$leaf -match '\.jar$'}}
                Resource {if($dir){$traits['pack.mcmeta']}else{$leaf -match '\.zip$'}}
                Hytale {if($dir){$traits['manifest.json'] -or $traits.jars -ge 2}else{$leaf -match '\.(jar|zip)$'}}
                Spt {$dir -and ($traits['package.json'] -or $traits.dll)}
                Bep {if($dir){$traits.dll}else{$leaf -match '\.dll$'}}
                Zomboid {$dir -and $traits.zomboid}
                UE {$dir -and ($traits['scripts\main.lua'] -or $traits['dlls\main.dll'])}
                Pak {
                    $stem=[IO.Path]::GetFileNameWithoutExtension($leaf)
                    !$dir -and $leaf -match '\.pak$' -and $leaf -notmatch '^(pakchunk|Pal-Windows)' -and
                    ![IO.File]::Exists((Local "$($r.path)\$stem.ucas")) -and ![IO.File]::Exists((Local "$($r.path)\$stem.utoc"))
                }
                Seven {$dir -and $traits.seven}
                Factory {$dir -and $traits['.uplugin']}
                Rust {!$dir -and $leaf -match '\.cs$'}
                Tmod {!$dir -and $leaf -match '\.tmod$'}
                default {$false}
            }
            $eligible=$r.manageable -and $known -and !$handled.ContainsKey($entry.FullName)
            $status=if($eligible){'Enabled'}else{'Unknown'}
            $category=if($dir -and ($traits.jars -ge 2 -or $traits.zomboid -gt 1 -or $traits.seven -gt 1)){'Pack'}else{$r.category}
            $items.Add($info+@{root=$r.path;leaf=$leaf;name=$leaf;category=$category;group=$r.group;status=$status})
        }
    }
    if($skipped){$issues.Add("$skipped linked, protected, empty, oversized or unreadable items were omitted. Review the installation manually.")}
    if($items.Where({$_.status -eq 'Unknown'},'First').Count){$issues.Add('Unknown items are read-only. Check loader metadata. Use the original provider or Downloads and recovery for managed packs.')}
    return @{roots=$roots.ToArray();items=$items.ToArray();issues=$issues.ToArray()}
}

function Get-BedrockPacks($State,$Folder,$Files){
    $props=Read-EditionText $State "$Folder\server.properties"
    $levels=@($props -split '\r?\n' | Where-Object {$_ -match '^\s*level-name\s*='})
    $world=$null
    if($levels.Count -eq 1){
        $name=($levels[0] -replace '^\s*level-name\s*=','').Trim()
        if($name -and $name -notmatch '[\\/]' -and (Resolve-EccModRelativePath $name) -ceq $name){
            $candidate=Local "$Folder\worlds\$name"
            if([IO.Directory]::Exists($candidate)){$world=$candidate}
        }
    }
    if(!$world){$State.issues.Add('No unique local world was resolved from level-name. World pack references are unknown.')}
    foreach($type in 'behavior','resource'){
        $kind=if($type -eq 'behavior'){'Behavior pack'}else{'Resource pack'}
        $refs=@{};$found=@{}
        if($world){
            $text=Read-EditionText $State "$world\world_$($type)_packs.json"
            if($null -ne $text){
                if($text -notmatch '^\s*\['){Refuse 'Invalid Bedrock world pack list. Check the selected world.'}
                try{$items=@(foreach($ref in (ConvertFrom-Json -InputObject $text -ErrorAction Stop)){$ref})}catch{Refuse 'Invalid Bedrock world pack list. Check the selected world.'}
                if($items.Count -gt 512){Refuse 'Too many world pack references to inspect safely.'}
                foreach($item in $items){
                    $key=Get-BedrockPackKey $item.pack_id $item.version
                    if(!$key -or $refs.ContainsKey($key)){Refuse 'Invalid or repeated Bedrock world pack reference.'}
                    $refs[$key]=$true
                }
            }
        }
        $roots=@("$Folder\$($type)_packs")
        if($world){$roots+="$world\$($type)_packs"}
        foreach($base in $roots){
            $dir=Local $base
            if(![IO.Directory]::Exists($dir)){continue}
            foreach($child in [IO.Directory]::EnumerateDirectories($dir)){
                if(++$State.visited -gt 1024){Refuse 'Too many Bedrock pack folders to inspect safely.'}
                $text=Read-EditionText $State "$child\manifest.json"
                $key=$null
                if($text -match '^\s*\{'){
                    try{
                        $pack=$text|ConvertFrom-Json -ErrorAction Stop
                        $types=@($pack.modules | ForEach-Object {$_.type})
                        if(($type -eq 'resource' -and 'resources' -in $types) -or
                           ($type -eq 'behavior' -and ('data' -in $types -or 'script' -in $types))){
                            $key=Get-BedrockPackKey $pack.header.uuid $pack.header.version
                        }
                    }catch{$key=$null}
                }
                if(!$key){$State.invalid++;continue}
                $uuid,$version=$key.Split('/')
                $label=([string]$pack.header.name -replace '[\p{Cc}\p{Cf}]',' ').Trim()
                if(!$label -or $label.Length -gt 160){$label=$kind}
                $row=@{kind='mod';name=$label;category=$kind;provider='Bedrock';projectId=$uuid;version=$version
                    status=if($refs.ContainsKey($key)){'World reference and manifest'}else{'Manifest only'}}
                if($found.ContainsKey($key)){
                    $found[$key].status=$row.status='Duplicate manifest'
                    $State.duplicates++
                }
                $found[$key]=$row
                $Files.Add($row)
            }
        }
        foreach($key in $refs.Keys){
            if($found.ContainsKey($key)){continue}
            $uuid,$version=$key.Split('/')
            $Files.Add(@{kind='mod';name=$kind;category=$kind;provider='Bedrock';projectId=$uuid;version=$version;status='World reference only'})
            $State.missing++
        }
    }
    if($State.invalid){$State.issues.Add("$($State.invalid) folders have missing, invalid or incompatible pack manifests.")}
    if($State.duplicates){$State.issues.Add('Duplicate Bedrock manifest identities need review.')}
    if($State.missing){$State.issues.Add('Some world references have no matching local UUID and version.')}
}
function Get-ArkMods($State,$Folder,$Profile,$Files){
    $evolved=$Profile.EditionId -eq 'ase'
    $ids=[ordered]@{}
    $value=$null
    if($evolved){
        $ini=Read-EditionText $State "$Folder\ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini"
        $server=$false
        foreach($line in ($ini -split '\r?\n')){
            if($line -match '^\s*\[([^\]]+)\]'){$server=$Matches[1] -eq 'ServerSettings';continue}
            if($server -and $line -match '^\s*ActiveMods\s*=(.*)$'){
                if($null -ne $value){Refuse 'Conflicting ActiveMods settings. Check the Evolved server INI.'}
                $value=$Matches[1].Trim()
            }
        }
        if($null -eq $value){$State.issues.Add('No ActiveMods setting found in the Windows server INI.')}
    }else{
        # Deliberately avoid guessing arguments inside quoted text or wrappers.
        $argsText=[string]$Profile.LaunchArgs
        $tokens=[regex]::Matches($argsText,'(?:^|\s)-mods=([^\s]+)(?=\s|$)','IgnoreCase')
        if($tokens.Count -gt 1){Refuse 'Conflicting Ascended mod lists. Check the saved launch arguments.'}
        if($tokens.Count -and $argsText -notmatch '["'']'){$value=$tokens[0].Groups[1].Value}
        else{$State.issues.Add('No unambiguous -mods list in the saved launch arguments. Check the Ascended launcher manually.')}
    }
    if($value){
        foreach($part in $value.Split(',')){
            $id=$part.Trim()
            if($id -notmatch '^[1-9][0-9]{0,17}\z' -or $ids.Contains($id) -or $ids.Count -ge 1024){
                Refuse 'Invalid, repeated or excessive ARK mod IDs. Review the edition-specific mod list.'
            }
            $ids[$id]=if($evolved){'Listed in ActiveMods'}else{'Listed in -mods'}
        }
    }
    if($evolved){
        $mods=Local "$Folder\ShooterGame\Content\Mods"
        if([IO.Directory]::Exists($mods)){
            foreach($path in [IO.Directory]::EnumerateDirectories($mods)){
                if(++$State.visited -gt 2048){Refuse 'Too many local ARK mod folders to inspect safely.'}
                $id=[IO.Path]::GetFileName((LocalPath $path))
                if($id -notmatch '^[1-9][0-9]{0,17}\z'){continue}
                $ids[$id]=if($ids.Contains($id)){'ActiveMods and local folder'}else{'Local folder only'}
            }
        }
    }
    foreach($id in $ids.Keys){
        $Files.Add(@{kind='mod';name="$($State.provider) $id";category='Mod ID';provider=$State.provider;projectId=$id;version='';status=$ids[$id]})
    }
}
# The caller sends opaque selections only. Resolve every destination again
# from the saved profile's adapter, never a path supplied by a client.
function Get-EccLocalSelectionKey([string[]]$Fields){
    $sha=[Security.Cryptography.SHA256]::Create()
    try{[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($Fields -join [char]0)))).Replace('-','')}
    finally{$sha.Dispose()}
}
function Test-EccLocalModEntry([string]$Path){
    $full=LocalPath $Path
    try{
        if([IO.File]::GetAttributes($full) -band [IO.FileAttributes]::ReparsePoint){Refuse 'A local mod location contains a link.'}
        return $true
    }catch{
        if((Get-EccLocalFailureKind $_.Exception) -eq 'missing'){return $false}
        throw
    }
}
function Assert-EccLocalModDigest($Path,$Record){
    $digest=Get-EccLocalModDigest $Path
    if($digest.hash -cne $Record.hash -or $digest.size -ne $Record.size -or $digest.isDirectory -ne $Record.isDirectory){
        Refuse 'Local mod or recovery contents changed. Refresh the list before retrying.'
    }
}
function Move-EccLocalModEntry($From,$To,$Record){
    Assert-EccLocalModDigest $From $Record
    if(Test-EccLocalModEntry $To){Refuse 'The mod destination is occupied. Preserve both copies and refresh.'}
    $source=LocalPath $From
    $target=LocalPath $To
    [Ecc.ModStageIO]::MoveOriginal($source,$target)
}
function Get-EccLocalModState($Policy,$Profile,$Folder){
    $null=Get-EccModStore $Policy.EccRoot $Policy.Prefix $Policy.Revision
    $base=(LocalPath $Folder).TrimEnd('\')
    $scope=Get-EccModScope $Policy.EccRoot $base
    $vault=LocalPath "$(Get-EccLocalModVault $Policy.EccRoot $base)\$($Policy.Prefix)"
    $library=Get-EccDisabledLibrary $Policy.EccRoot $base
    $legacyVault=LocalPath "$base\ECC-Local-Mods\$($Policy.Prefix)"
    $history=Read-EccModIndex $vault
    if(!$history.Key -and [IO.Directory]::Exists($legacyVault)){
        $history.Rows=(Read-EccModIndex $legacyVault).Rows
    }
    $inventory=Get-EccLocalModInventory $Policy $Profile $base
    $interrupted=0
    $roots=@{}
    $entries=@{}
    foreach($rootInfo in $inventory.roots){
        $dir=(LocalPath $rootInfo.path).TrimEnd('\')
        if(!$dir.StartsWith("$base\",[StringComparison]::OrdinalIgnoreCase) -or
           $dir.StartsWith("$base\ECC-Local-Mods\",[StringComparison]::OrdinalIgnoreCase) -or $dir -eq "$base\ECC-Local-Mods"){
            Refuse 'A local mod folder is outside the supported server locations.'
        }
        $roots[$dir]=$rootInfo
    }
    foreach($item in $inventory.items){
        if(!$roots.ContainsKey($item.root) -or $item.leaf -match '[\\/]' -or (Resolve-EccModRelativePath $item.leaf) -cne $item.leaf){
            Refuse 'Invalid mod inventory location. Check the installation and refresh.'
        }
        $active=LocalPath "$($item.root)\$($item.leaf)"
        if($entries.ContainsKey($active)){Refuse 'Local mod locations overlap. Resolve the duplicate before making changes.'}
        $entries[$active]=@{item=$item;root=$roots[$item.root];active=$active;source=$active;status=$item.status}
    }
    foreach($record in $history.Rows){
        if($record.scope -cne $scope -or $record.prefix -cne $Policy.Prefix -or $record.id -cnotmatch '^[0-9a-f]{32}\z' -or
           $record.hash -notmatch '^[0-9a-f]{64}\z' -or $record.isDirectory -isnot [bool] -or
           $record.leaf -match '[\\/]' -or (Resolve-EccModRelativePath $record.leaf) -cne $record.leaf -or
           ($record.relativeRoot -cne 'Pal\Content\Paks\~mods' -and (Resolve-EccModRelativePath $record.relativeRoot) -cne $record.relativeRoot)){
            Refuse 'This local mod snapshot does not match the saved server folder. Preserve the recovery files.'
        }
        $dir=LocalPath "$base\$($record.relativeRoot)"
        if(!$roots.ContainsKey($dir)){Refuse 'A saved mod root is no longer recognized. Check the server edition and loader.'}
        $active=LocalPath "$dir\$($record.leaf)"
        $store=LocalPath "$vault\$($record.id)"
        $entry=$entries[$active]
        if($entry.record){Refuse 'Duplicate local mod history. Preserve the recovery files.'}
        if(!$entry){
            $entry=@{item=$record;root=$roots[$dir];active=$active;source=$null;status='Removed'}
            $entries[$active]=$entry
        }
        $entry.record=$record
        $entry.store=$store
        $entry.disabled="$store\Disabled"
        if($record.disabledLibrary -and $record.disabledLibrary -ne $library){
            Refuse 'Reconnect the original disabled mod library before changing these mods.'
        }
        if($library){
            $entry.disabled=LocalPath "$library\Local\$scope\$($Policy.Prefix)\$($record.id)\$($record.leaf)"
            if(Test-EccLocalModEntry $entry.disabled){
                if(!$record.disabledLibrary -or $entry.source){$entry.status='Unknown';$entry.libraryConflict=$true}
                else{
                    $entry.source=$entry.disabled
                    $entry.sourceState='Disabled'
                    $entry.status='Disabled'
                    Assert-EccLocalModDigest $entry.source $record
                }
            }
        }
        $entry.legacyStore=LocalPath "$legacyVault\$($record.id)"
        $entry.removedRoot=LocalPath "$($Policy.EccRoot)\Requirements\GameWork\RemovedMods\$($Policy.Prefix)\$($record.id)"
        if($record.prior){
            if($record.prior -cnotin 'Enabled','Disabled','Removed','RemovedDisabled','Missing'){Refuse 'Invalid local mod recovery state.'}
            $entry.prior=$record.prior
            $interrupted++
        }
        $conflict=$entry.libraryConflict -or ($entry.source -ne $active -and (Test-EccLocalModEntry $active)) -or $entry.item.hash -cne $record.hash
        if($record.disabledLibrary -and !$record.prior -and $entry.source -ne $entry.disabled){$conflict=$true}
        foreach($location in $store,$entry.legacyStore){
            foreach($state in 'Disabled','Removed','RemovedDisabled'){
                if(!(Test-EccLocalModEntry "$location\$state")){continue}
                if($entry.source){$conflict=$true;continue}
                $entry.source="$location\$state"
                $entry.sourceState=$state
                $entry.status=if($state -eq 'RemovedDisabled'){'Removed'}else{$state}
                Assert-EccLocalModDigest $entry.source $record
            }
        }
        foreach($state in 'Removed','RemovedDisabled'){
            $path=LocalPath "$($entry.removedRoot)\$state\$($record.leaf)"
            if(!(Test-EccLocalModEntry $path)){continue}
            if($entry.source){$conflict=$true;continue}
            $entry.source=$path
            $entry.sourceState=$state
            $entry.status='Removed'
            Assert-EccLocalModDigest $path $record
        }
        if(!$entry.source){$conflict=$true}
        if($conflict){$entry.status='Unknown'}
    }
    $lookup=@{}
    $public=[Collections.Generic.List[object]]::new()
    foreach($entry in ($entries.Values | Sort-Object active)){
        $item=$entry.item
        $managed=$null -ne $entry.record
        $safe=$entry.root.manageable -eq $true -and $entry.status -in 'Enabled','Disabled','Removed'
        $key=Get-EccLocalSelectionKey @($Policy.Prefix,$Policy.Revision,$scope,$entry.active,$item.hash,$entry.status,$entry.record.id,$entry.source,$entry.prior,$library)
        $restore=$safe -and $managed -and $(if($interrupted){[bool]$entry.prior}else{$entry.status -eq 'Removed'})
        $safe=$safe -and !$interrupted
        $row=@{key=$key;name=$item.name;category=$item.category;group=$item.group;status=$entry.status;size=[long]$item.size;managed=$managed
            canAdopt=($safe -and !$managed -and $entry.status -eq 'Enabled')
            canDisable=($safe -and $managed -and $entry.status -eq 'Enabled')
            canEnable=($safe -and $managed -and $entry.status -eq 'Disabled')
            canRemove=($safe -and $managed -and $entry.status -in 'Enabled','Disabled')
            canRestore=$restore}
        $public.Add($row)
        $entry.row=$row
        $lookup[$key]=$entry
    }
    $message=if($interrupted){"Interrupted local mod change. Restore the $interrupted marked items to their previous state before making other changes. Keep conflicting copies."}
        else{'Adopt records file identity only. Disable and Remove move the original. No backup copies are made.'}
    return @{vault=$vault;history=$history;scope=$scope;lookup=$lookup;interrupted=$interrupted;library=$library
        result=@{items=$public.ToArray();issues=@($inventory.issues);message=$message}}
}
function Invoke-EccLocalMods($Policy,$Profile,$Folder,$Request){
    $op=$Request.op
    if($op -cnotin 'List','Adopt','Disable','Enable','Remove','Restore'){Refuse 'Choose a local mod action.'}
    if($op -cne 'List'){
        if($Request.confirmed -isnot [bool] -or !$Request.confirmed -or $Request.keys -isnot [array] -or
           !$Request.keys.Count -or $Request.keys.Count -gt 512){Refuse 'Review and confirm the selected local mods first.'}
        Assert-EccModLease $Policy.CanApply
    }
    $state=Get-EccLocalModState $Policy $Profile $Folder
    if($op -ceq 'List'){return $state.result}
    $selection=[Collections.Generic.List[object]]::new()
    $seen=@{}
    foreach($key in $Request.keys){
        if($key -isnot [string] -or $key -cnotmatch '^[0-9A-F]{64}\z' -or $seen.ContainsKey($key) -or
           !$state.lookup.ContainsKey($key) -or !$state.lookup[$key].row["can$op"]){Refuse 'Mod selection is stale, duplicated or protected. Refresh and review the current files.'}
        $seen[$key]=$true
        $entry=$state.lookup[$key]
        if($entry.record -and !$entry.record.metadataOnly){Assert-EccLocalModDigest "$($entry.legacyStore)\snapshot" $entry.record}
        if($op -ne 'Adopt'){
            $entry.destination=switch($op){
                'Disable' {$entry.disabled}
                'Remove' {
                    $label=if($entry.status -eq 'Disabled'){'RemovedDisabled'}else{'Removed'}
                    "$($entry.removedRoot)\$label\$($entry.record.leaf)"
                }
                'Restore' {
                    if($entry.prior -eq 'Missing'){"$($entry.store)\Removed"}
                    elseif($entry.prior -in 'Removed','RemovedDisabled'){"$($entry.removedRoot)\$($entry.prior)\$($entry.record.leaf)"}
                    elseif($entry.prior -eq 'Disabled' -or (!$entry.prior -and $entry.sourceState -eq 'RemovedDisabled')){$entry.disabled}
                    else{$entry.active}
                }
                default {$entry.active}
            }
            if($entry.source -and [IO.Path]::GetPathRoot($entry.source) -ne [IO.Path]::GetPathRoot($entry.destination)){
                if($op -eq 'Disable'){Refuse 'The game and ECC are on different drives. Select a disabled mod library on the game drive. ECC will not copy the mod.'}
                Refuse 'The original and destination are on different drives. ECC will not copy the mod.'
            }
        }
        $selection.Add($entry)
    }
    $vault=$state.vault
    $journal=[Collections.Generic.List[object]]::new()
    $marked=$false
    try{
        [void][IO.Directory]::CreateDirectory((LocalPath $vault))
        if($op -cne 'Adopt' -and !$state.interrupted){
            # Publish the entire group's pre-change state atomically before
            # moving anything. A subsequent process offers explicit recovery.
            foreach($entry in $selection){
                $before=if(!$entry.source){'Missing'}elseif($entry.source -eq $entry.active){'Enabled'}else{$entry.sourceState}
                Add-Member -InputObject $entry.record -NotePropertyName prior -NotePropertyValue $before -Force
                if($op -eq 'Disable' -and $state.library){
                    Add-Member -InputObject $entry.record -NotePropertyName disabledLibrary -NotePropertyValue $state.library -Force
                }
            }
            Assert-EccModLease $Policy.CanApply
            Save-EccModIndex $state.history
            $marked=$true
        }
        foreach($entry in $selection){
            Assert-EccModLease $Policy.CanApply
            if($op -ceq 'Adopt'){
                $item=$entry.item
                $id=[guid]::NewGuid().ToString('N')
                $store=LocalPath "$vault\$id"
                [Ecc.ModStageIO]::Reserve($store)
                Assert-EccLocalModDigest $entry.active $item
                $state.history.Rows.Add(@{id=$id;scope=$state.scope;prefix=$Policy.Prefix;revision=$Policy.Revision;metadataOnly=$true
                    relativeRoot=$item.root.Substring($Folder.TrimEnd('\').Length+1);leaf=$item.leaf
                    name=$item.name;group=$item.group;category=$item.category;hash=$item.hash;size=$item.size;isDirectory=$item.isDirectory})
                continue
            }
            $source=$entry.source
            $dest=$entry.destination
            if($source -eq $dest -or (!$source -and $entry.prior -eq 'Missing')){continue}
            if(!$source){Refuse 'The original file is missing. Review any legacy files manually.'}
            if($state.library -and $state.library -ne (Get-EccDisabledLibrary $Policy.EccRoot $Folder)){
                Refuse 'The disabled mod library changed. Refresh before continuing.'
            }
            if($dest -ne $entry.active){[void][IO.Directory]::CreateDirectory((LocalPath ([IO.Path]::GetDirectoryName($dest))))}
            Move-EccLocalModEntry $source $dest $entry.record
            $journal.Add(@{source=$source;dest=$dest;record=$entry.record})
            Assert-EccLocalModDigest $dest $entry.record
        }
        Assert-EccModLease $Policy.CanApply
        if($op -cne 'Adopt'){
            foreach($entry in $selection){
                $entry.record.prior=$null
                if($entry.destination -eq $entry.active){$entry.record.PSObject.Properties.Remove('disabledLibrary')}
            }
        }
        Save-EccModIndex $state.history
    }catch{
        $incomplete=$false
        for($i=$journal.Count-1;$i -ge 0;$i--){
            $move=$journal[$i]
            try{Move-EccLocalModEntry $move.dest $move.source $move.record}
            catch{$incomplete=$true}
        }
        if(!$incomplete -and $marked){
            try{
                $rollback=Read-EccModIndex $state.vault
                foreach($record in $rollback.Rows){
                    if($record.prior -eq 'Enabled'){$record.PSObject.Properties.Remove('disabledLibrary')}
                    if($record.prior){$record.prior=$null}
                }
                Save-EccModIndex $rollback
            }catch{$incomplete=$true}
        }
        if($incomplete){Refuse 'Mod recovery is incomplete. Keep Requirements\GameWork in ECC and all existing files. Refresh and restore interrupted entries before restarting.'}
        Refuse 'Local mod operation stopped. Earlier moves were reversed. Check permissions, available space and file changes.'
    }
    # The transaction is already durable. A failed refresh cannot undo it.
    try{$result=(Get-EccLocalModState $Policy $Profile $Folder).result}
    catch{return @{items=@();issues=@('Refresh the local inventory before making further changes.');message='The local mod change was saved. The new inventory could not be read.'}}
    if(!$state.interrupted -or $selection.Count -eq $state.interrupted){
        $location=switch($op){
            Disable {
                if($state.library){' Original moved into the selected disabled mod library.'}
                else{" Original moved under Requirements\GameWork\LocalMods\$($state.scope.Substring(0,16))\$($Policy.Prefix) in ECC."}
            }
            Remove {" Original moved under Requirements\GameWork\RemovedMods\$($Policy.Prefix) in ECC."}
            Restore {' Restored the previous enabled or disabled state.'}
            default {''}
        }
        $result.message="$op completed for $($selection.Count) local item(s).$location No backup copy was made. Restart the server to load changes."
    }
    return $result
}
function Get-EditionMods($Profile,$Game,$Folder,$Files){
    $id=$Profile.EditionId
    # The bridge has checked the package markers with Assert-EccEditionIdentity.
    # Resolve relative to the checked executable, including nested Steam packages.
    $path=LocalPath ([IO.Path]::Combine($Folder,$Profile.Executable))
    $stream=[IO.File]::OpenRead($path)
    try{[Ecc.ModStageIO]::EnsureRegular($stream)}finally{$stream.Dispose()}
    $Folder=[IO.Path]::GetDirectoryName($path)
    if($Game -eq 'Ark'){$Folder=$Folder -replace '\\ShooterGame\\Binaries\\Win64$',''}
    $state=@{issues=[Collections.Generic.List[string]]::new();bytes=0L;visited=0;duplicates=0;missing=0;invalid=0
        provider=@{bed='Bedrock';ase='Steam Workshop';asa='CurseForge'}[$id]}
    if($id -eq 'bed'){Get-BedrockPacks $state $Folder $Files}
    else{Get-ArkMods $state $Folder $Profile $Files}
    return @{id=$id;provider=$state.provider;readOnly=$true;issues=$state.issues.ToArray()
        message='Local inventory only. Provider identity, downloads, client requirements and actual loading are unverified. File changes are unavailable.'}
}

# LocalMods edits one reference list at a time. Shared assets stay in place,
# including when a disabled entry is retired from this world's managed set.
function Get-EccEditionStamp([string]$Text){
    [Ecc.ConfigFiles]::Hash([Text.Encoding]::UTF8.GetBytes($Text))
}
function Get-EccEditionDocument([string]$Path,[switch]$Editable){
    $path=LocalPath $Path
    if(!(Test-EccLocalEntry $path)){return @{path=$path;hash='absent';text='';bom=$false}}
    $bytes=Read-EccModBytes $path 1MB
    try{$text=[Text.UTF8Encoding]::new($false,$true).GetString($bytes)}
    catch{Refuse 'Check the UTF-8 encoding of the selected mod configuration.'}
    if($text.Contains([char]0)){Refuse 'Binary mod configuration cannot be changed.'}
    $bom=$text[0] -eq [char]0xfeff
    if($bom){$text=$text.Substring(1)}
    $hash=[Ecc.ConfigFiles]::Hash($bytes)
    if($Editable){
        $source=[Ecc.ConfigFiles]::ReadExistingConfig($path,$null)
        if($source.ContentHash -cne $hash){Refuse 'The configuration changed. Refresh the pack list.'}
        $hash=$source.Hash
    }
    return @{path=$path;hash=$hash;text=$text;bom=$bom}
}
function Get-EccEditionConfig($Profile,$Install){
    $groups=@{}
    $packs=@{}
    $scope=$Install
    $worldStamp=''
    if($Profile.EditionId -eq 'bed'){
        $props=Get-EccEditionDocument "$Install\server.properties"
        $lines=[regex]::Matches($props.text,'(?im)^[ \t]*level-name[ \t]*=([^\r\n]*)')
        if($lines.Count -ne 1){Refuse 'Set one level-name in server.properties before managing world packs.'}
        $name=$lines[0].Groups[1].Value.Trim()
        if(!$name -or $name -match '[\\/]' -or (Resolve-EccModRelativePath $name) -cne $name){Refuse 'Review the Bedrock world folder name.'}
        $scope=LocalPath "$Install\worlds\$name"
        if(!(Test-EccLocalEntry $scope -Directory)){Refuse 'The selected Bedrock world is missing. Review level-name.'}
        $worldStamp=$props.hash
        foreach($type in 'behavior','resource'){
            $group=$type+' pack'
            $doc=Get-EccEditionDocument "$scope\world_$($type)_packs.json" -Editable
            $doc.order=[Collections.Generic.List[string]]::new()
            $doc.refs=@{}
            if($doc.hash -ne 'absent'){
                if($doc.text -notmatch '^\s*\['){Refuse 'Invalid Bedrock world pack list.'}
                try{$items=ConvertFrom-Json -InputObject $doc.text -ErrorAction Stop}
                catch{Refuse 'Invalid Bedrock world pack list.'}
                foreach($item in $items){
                    $key=Get-BedrockPackKey $item.pack_id $item.version
                    if(!$key -or $doc.refs.ContainsKey($key) -or $doc.order.Count -ge 512 -or
                       @($item.PSObject.Properties.Name | Where-Object {$_ -cnotin 'pack_id','version'}).Count){
                        Refuse 'Unsupported or repeated world pack reference. Review the selected world manually.'
                    }
                    $doc.order.Add($key)
                    $doc.refs[$key]=$item
                }
            }
            $groups[$group]=$doc
            foreach($base in "$Install\$($type)_packs","$scope\$($type)_packs"){
                if(!(Test-EccLocalEntry (LocalPath $base) -Directory)){continue}
                foreach($child in [IO.Directory]::EnumerateDirectories($base)){
                    if(++$visited -gt 1024){Refuse 'Too many Bedrock pack folders.'}
                    $child=LocalPath $child
                    if(!(Test-EccLocalEntry (LocalPath "$child\manifest.json"))){continue}
                    $manifest=Get-EccEditionDocument "$child\manifest.json"
                    try{$pack=ConvertFrom-Json -InputObject $manifest.text -ErrorAction Stop}catch{continue}
                    $key=Get-BedrockPackKey $pack.header.uuid $pack.header.version
                    if(!$key){continue}
                    $identity="$group|$key"
                    if($packs.ContainsKey($identity)){$packs[$identity].duplicate=$true;continue}
                    $packs[$identity]=@{directory=$child;manifest=$manifest.hash;version=$pack.header.version}
                }
            }
        }
    }elseif($Profile.EditionId -eq 'ase'){
        $doc=Get-EccEditionDocument "$Install\ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini" -Editable
        $doc.order=[Collections.Generic.List[string]]::new()
        $section=$false
        $sections=0
        foreach($line in [regex]::Matches($doc.text,'(?m)^[^\r\n]+')){
            if($line.Value -match '^\s*\[([^\]]+)\]'){
                $section=$Matches[1] -eq 'ServerSettings'
                if($section){$sections++;$doc.insert=$line.Index+$line.Length}
            }elseif($section -and $line.Value -match '^(\s*ActiveMods\s*=\s*)(.*)$'){
                if($doc.line){Refuse 'Conflicting ActiveMods settings.'}
                $doc.line=$line
                $doc.prefix=$Matches[1]
                $value=$Matches[2].Trim()
                if($value){
                    foreach($part in $value.Split(',')){
                        $id=$part.Trim()
                        if($id -notmatch '^[1-9][0-9]{0,17}\z' -or $doc.order.Contains($id)){Refuse 'Check ActiveMods for invalid or repeated IDs.'}
                        $doc.order.Add($id)
                    }
                }
            }
        }
        if($sections -ne 1 -or $Profile.LaunchArgs -match '(?:^|[?\s-])(?:ActiveMods|GameModIds|mods)\s*='){
            Refuse 'Use one [ServerSettings] section without launcher mod overrides before managing ActiveMods.'
        }
        $groups['Mod ID']=$doc
    }
    return @{groups=$groups;packs=$packs;scope=$scope;worldStamp=$worldStamp}
}
function Get-EccEditionReview($Policy,$Profile,$Folder){
    $edition=$Profile.EditionId
    if($edition -cnotin 'bed','ase','asa'){Refuse 'Choose a saved Bedrock or ARK edition.'}
    $files=[Collections.Generic.List[object]]::new()
    $game=if($edition -eq 'bed'){'Minecraft'}else{'Ark'}
    $null=Get-EditionMods $Profile $game $Folder $files
    $install=[IO.Path]::GetDirectoryName((LocalPath ([IO.Path]::Combine($Folder,$Profile.Executable))))
    if($game -eq 'Ark'){$install=$install -replace '\\ShooterGame\\Binaries\\Win64$',''}
    $root=(LocalPath $Policy.EccRoot).TrimEnd('\')
    if($install -eq $root -or ($root+'\').StartsWith($install+'\',[StringComparison]::OrdinalIgnoreCase) -or
       ($install.StartsWith($root+'\',[StringComparison]::OrdinalIgnoreCase) -and $install.Substring($root.Length+1) -notmatch '^(Servers|Games)\\[^\\]+')){
        Refuse 'Choose a dedicated game installation outside ECC application files.'
    }
    $config=Get-EccEditionConfig $Profile $install
    $scope=Get-EccModScope $root $config.scope
    $store=LocalPath ((Get-EccModStore $root $Policy.Prefix $Policy.Revision)+"\Local-$edition-$scope")
    $index=Read-EccModIndex $store
    $history=if($index.Key){Get-EccModHash $index.Path}else{'new'}
    $managed=@{}
    foreach($record in $index.Rows){$managed[$record.identity]=$record}
    $items=[Collections.Generic.List[object]]::new()
    $lookup=@{}
    $budget=@{nodes=0;bytes=0L}
    $seen=@{}
    foreach($file in $files){
        $group=$file.category
        $id=$file.projectId
        $doc=$config.groups[$group]
        $source=$null
        $hash=$config.worldStamp
        if($edition -eq 'bed'){
            $id+='/'+$file.version
            $source=$config.packs["$group|$id"]
            if($source.duplicate -or $file.status -in 'Duplicate manifest','World reference only'){$source=$null}
        }elseif($edition -eq 'ase' -and $file.status -ne 'Listed in ActiveMods'){
            $source=@{directory=LocalPath "$install\ShooterGame\Content\Mods\$id"}
        }
        $identity=Get-EccEditionStamp "$group|$id"
        if($seen[$identity]){continue}
        $seen[$identity]=$true
        $record=$managed[$identity]
        $eligible=$null -ne $source
        $size=$null
        if($eligible){
            $info=Get-EccLocalModDigest $source.directory $budget
            $size=$info.size
            $hash+="|$($doc.hash)|$($source.manifest)|$($info.hash)"
        }
        $active=$doc -and $doc.order.Contains($id)
        $removed=$record -and $record.removed -and !$active
        $status=if($edition -eq 'asa'){'Enabled'}elseif(!$eligible){'Unknown'}elseif($active){'Enabled'}elseif($removed){'Removed'}else{'Disabled'}
        $owned=$eligible -and $null -ne $record
        $canEnable=$owned -and $status -eq 'Disabled' -and $doc.hash -ne 'absent'
        if($canEnable -and $edition -eq 'bed' -and @($doc.order|Where-Object {$_ -like "$($file.projectId)/*"}).Count){$canEnable=$false}
        $key=Get-EccEditionStamp "$scope|$($Policy.Revision)|$identity|$hash|$history|$status"
        $label=if($edition -eq 'bed'){"$($file.name) $($file.version)"}else{$file.name}
        $item=@{key=$key;name=$label;category=$group;group=$group;status=$status;managed=$owned;size=$size
            canAdopt=$eligible -and !$owned;canDisable=$owned -and $active;canEnable=$canEnable
            canRemove=$owned -and $status -eq 'Disabled';canRestore=$owned -and $status -eq 'Removed'}
        $items.Add($item)
        $lookup[$key]=@{item=$item;id=$id;identity=$identity;record=$record;doc=$doc;source=$source}
    }
    return @{items=$items.ToArray();lookup=$lookup;index=$index;store=$store;config=$config}
}

function Set-EccEditionReferences($Policy,$Profile,$Selection,[string]$Action){
    $doc=$Selection[0].doc
    if(!$doc.hash -or $doc.hash -eq 'absent'){
        Refuse 'Generate the world pack list in the game first, then refresh the installed list. ECC only edits an existing configuration.'
    }
    $order=$doc.order
    if($Action -eq 'Disable'){
        foreach($entry in $Selection){
            if(!$order.Remove($entry.id)){Refuse 'Reference changed. Refresh the installed list.'}
        }
    }else{
        foreach($entry in ($Selection|Sort-Object {$_.record.position})){
            if($Profile.EditionId -eq 'bed'){
                $uuid=$entry.id.Split('/')[0]
                if($order.Count -ge 512 -or @($order|Where-Object {$_ -like "$uuid/*"}).Count){
                    Refuse 'Review the world pack limit and other versions with the same pack ID.'
                }
                $doc.refs[$entry.id]=@{pack_id=$uuid;version=$entry.source.version}
            }elseif($order.Count -ge 1024){Refuse 'Review the Evolved mod count.'}
            $position=[Math]::Min([int]$entry.record.position,$order.Count)
            if($position -lt 0){$position=$order.Count}
            $order.Insert($position,$entry.id)
        }
    }
    if($Profile.EditionId -eq 'bed'){
        $refs=@(foreach($id in $order){$doc.refs[$id]})
        $text=ConvertTo-Json -InputObject $refs -Depth 5 -Compress
    }elseif($doc.line){
        $text=$doc.text.Remove($doc.line.Index,$doc.line.Length).Insert($doc.line.Index,($doc.prefix+($order -join ',')))
    }else{
        $newline=if($doc.text.Contains([char]13)){[Environment]::NewLine}else{[string][char]10}
        $text=$doc.text.Insert($doc.insert,$newline+'ActiveMods='+($order -join ','))
    }
    Assert-EccModLease $Policy.CanApply
    $path=LocalPath $doc.path
    $dir=[IO.Path]::GetDirectoryName($path)
    $name=[IO.Path]::GetFileName($path)
    if(([Ecc.ConfigFiles]::ReadExistingConfig($path,$null)).Hash -cne $doc.hash){Refuse 'The configuration changed. Review the installed list again.'}
    # Recheck the revision at commit. Never return INI text.
    $written=[Ecc.ConfigFiles]::SaveExistingConfig($Root,$dir,$name,$text,$doc.hash,65001,$doc.bom,$null)
    if(([Ecc.ConfigFiles]::ReadExistingConfig($path,$null)).Hash -cne $written.Hash){Refuse 'The saved list could not be verified. Check the current configuration before retrying.'}
}
function Invoke-EccEditionMods($Policy,$Profile,$Folder,$Request){
    $op=$Request.op
    if($op -isnot [string] -or $op -cnotin 'List','Adopt','Enable','Disable','Remove','Restore'){Refuse 'Choose a supported local mod action.'}
    if($Profile.EditionId -eq 'asa'){
        if($op -ne 'List'){Refuse 'Use a confirmed Ascended profile update to change the saved launcher list.'}
        $null=Assert-EccEditionIdentity -Profile $Profile -PassThru
        $plan=Get-EccAscendedModSelection $Profile $Policy.Revision
        return @{items=$plan.items;message='Saved -mods list only. Enable or disable reviewed CurseForge IDs in their original order. Back up the world first. Verify availability, client requirements and the startup log separately.'}
    }
    $review=Get-EccEditionReview $Policy $Profile $Folder
    $message='Adopt a local item to manage its references. Disable before removing. Remove retires the entry only. Shared files stay in place. Back up the world before changing the load list.'
    if($review.config.groups.Values.hash -contains 'absent'){$message+=' Generate any missing pack lists in the game and refresh before enabling packs.'}
    if($op -ne 'List'){
        if($Request.confirmed -isnot [bool] -or !$Request.confirmed -or $Request.keys -isnot [array] -or
           $Request.keys.Count -lt 1 -or $Request.keys.Count -gt 512){Refuse 'Confirm a selection of 1 to 512 reviewed local entries.'}
        Assert-EccModLease $Policy.CanApply
        $selected=[Collections.Generic.List[object]]::new()
        $seen=@{}
        foreach($key in $Request.keys){
            if($key -isnot [string] -or $key -cnotmatch '\A[A-F0-9]{64}\z' -or $seen[$key] -or !$review.lookup.ContainsKey($key)){
                Refuse 'Inventory changed or the selection was repeated. Refresh the installed list before retrying.'
            }
            $seen[$key]=$true
            $entry=$review.lookup[$key]
            if(!$entry.item["can$op"]){Refuse 'The selected action is unavailable. Review ownership, activation and duplicate versions.'}
            if($selected.Count -and $selected[0].item.group -ne $entry.item.group){Refuse 'Select one pack type per change so its reference list can be saved atomically.'}
            $selected.Add($entry)
        }
        $index=$review.index
        foreach($entry in $selected){
            if($op -eq 'Adopt'){
                $index.Rows.Add(@{identity=$entry.identity;removed=$false;position=$entry.doc.order.IndexOf($entry.id)})
            }elseif($op -in 'Remove','Restore'){
                $entry.record.removed=$op -eq 'Remove'
            }elseif($op -eq 'Disable'){
                # Persist the original position before the single config commit.
                # Actual activation always comes from the game, never the index.
                $entry.record.position=$entry.doc.order.IndexOf($entry.id)
            }
        }
        if($op -ne 'Enable'){
            Assert-EccModLease $Policy.CanApply
            $null=[IO.Directory]::CreateDirectory((LocalPath $review.store))
            Save-EccModIndex $index
        }
        if($op -in 'Enable','Disable'){
            if($Profile.EditionId -eq 'bed' -and (Get-EccModHash (Join-Path (Split-Path (Split-Path $review.config.scope)) 'server.properties')) -cne $review.config.worldStamp){
                Refuse 'The selected world changed. Refresh the pack list.'
            }
            Set-EccEditionReferences $Policy $Profile $selected $op
            $message='Saved the load list. ECC does not back up server files. Check dependencies and the next startup log. Shared files remain in place.'
        }else{
            $message='Updated the ECC managed list only. Shared files and game configuration remain in place.'
        }
        $review=Get-EccEditionReview $Policy $Profile $Folder
        Assert-EccModLease $Policy.CanApply
    }
    return @{items=$review.items;message=$message}
}

function FileId($entry){
    [Ecc.ConfigFiles]::Hash($utf8.GetBytes($entry.FullName+'|'+$entry.LastWriteTimeUtc.Ticks))
}
function Read-SptDownloadReceipt([string]$zip,[string]$project,[string]$release){
    # Check the filename against the original provider selection even on List.
    # Staging separately verifies the archive digest before preview and install.
    $receipt=Get-SptForgeReceipt $zip
    if(![IO.File]::Exists($receipt)){Refuse 'Missing download receipt. Download this release again.'}
    try{
        if([IO.FileInfo]::new($receipt).Length -gt 1MB){throw 'Oversized receipt.'}
        $json=[IO.File]::ReadAllText($receipt).Trim()
        if(!$json.StartsWith('{')){throw 'Invalid receipt.'}
        $meta=ConvertFrom-Json -InputObject $json -ErrorAction Stop
    }catch{Refuse 'Unreadable Forge download receipt. Review the cached archive and download it again.'}
    if($meta.modId -is [array] -or $meta.versionId -is [array] -or
       [string]$meta.modId -cne $project -or [string]$meta.versionId -cne $release -or
       $meta.hash -isnot [string] -or $meta.hash -notmatch '\A[0-9a-f]{64}\z' -or
       $meta.size -is [array] -or [string]$meta.size -cne [string][IO.FileInfo]::new($zip).Length){
        Refuse 'Forge receipt does not match the selected project, release or archive. Review the cached files and download this release again.'
    }
    return $meta
}
# Review only requested targets on the game worker, inside the existing
# Hytale or Invoke-SptMods diagnostic span.
function Get-ReviewedModContent([string]$path,[string]$expected=''){
    $rootPath=Local $path
    $sha=[Security.Cryptography.SHA256]::Create()
    try{
        $pending=[Collections.Generic.Stack[string]]::new()
        $pending.Push($rootPath)
        $rows=[Collections.Generic.List[string]]::new()
        while($pending.Count){
            $next=$pending.Pop()
            $flags=[IO.File]::GetAttributes($next)
            if($flags -band [IO.FileAttributes]::ReparsePoint){Refuse 'The reviewed mod contains a link. Review its files manually.'}
            $relative=$next.Substring($rootPath.Length)
            if($flags -band [IO.FileAttributes]::Directory){
                $rows.Add("D|$relative")
                foreach($child in [IO.Directory]::EnumerateFileSystemEntries($next)){
                    if($pending.Count+$rows.Count -ge 4096){Refuse 'The selected mod exceeds the delegated file review limit. Use the mod manager.'}
                    $pending.Push($child)
                }
            }else{
                $stream=[IO.File]::OpenRead($next)
                try{
                    $script:reviewBytes+=$stream.Length
                    if($script:reviewBytes -gt 1GB){Refuse 'The selected page exceeds the delegated review limit of 1 GiB. Use the mod manager.'}
                    $rows.Add("F|$relative|"+[BitConverter]::ToString($sha.ComputeHash($stream)))
                }finally{$stream.Dispose()}
            }
        }
        $rows.Sort([StringComparer]::Ordinal)
        $digest=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($rows -join "`n")))).Replace('-','')
        if($expected -and $digest -cne $expected){Refuse 'Mod contents changed after review. No toggle was sent. Refresh the installed list and review the mod again.'}
        return $digest
    }finally{$sha.Dispose()}
}
function AddListing([string]$path,[string]$kind,[string]$pattern,[int]$depth=0){
    $path=Local $path
    if(![IO.Directory]::Exists($path) -or $seen[$path]){return}
    $seen[$path]=$true
    if($seen.Count -gt 2500){Refuse 'Too many subfolders. Narrow the configured game folder.'}
    foreach($entry in [IO.DirectoryInfo]::new($path).EnumerateFileSystemInfos()){
        if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        if($entry -is [IO.DirectoryInfo]){
            if($depth -gt 0){AddListing $entry.FullName $kind $pattern ($depth-1)}
            continue
        }
        if($entry.Name -notmatch $pattern){continue}
        if($result.files.Count -ge 1000){Refuse 'Too many files. Narrow the configured game folder.'}
        $label=if($kind -eq 'mod'){$entry.Directory.Name}else{$entry.Name}
        $result.files.Add(@{kind=$kind;fileId=(FileId $entry);name=$label;size=$entry.Length;folder=$entry.DirectoryName})
    }
}
function Fika {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $detection=Get-EccFikaInstallation $profile
    if($operation -eq 'FikaPreference'){
        if($request.enabled -isnot [bool]){Refuse 'Select the Fika auto-start preference.'}
        if($request.enabled -and $detection.Status -ne 'Detected'){Refuse 'Install FikaHeadlessManager.exe in the SPT folder first.'}
        Set-EccFikaManualChoice $profile $request.enabled
        $guard=[IO.File]::Open((Local "$profiles\.ecc-create.lock"),'OpenOrCreate','ReadWrite','None')
        try{
            $stage=[IO.Directory]::CreateDirectory("$profiles\.ecc-profile-stage-$([guid]::NewGuid().ToString('N'))")
            try{
                $file=Save-GameProfile -Profile $profile -ProfilesDir $stage.FullName
                $saved=[Ecc.ConfigFiles]::SaveOwned($profiles,$stored.name,[IO.File]::ReadAllText($file),$stored.hash,65001,$true,$null)
                $result.profileRevision=$saved.Hash
            }finally{
                if($file -and [IO.Path]::GetDirectoryName($file) -eq $stage.FullName){[IO.File]::Delete($file)}
                $stage.Delete()
            }
        }finally{$guard.Dispose()}
        $result.message='Fika auto-start preference saved.'
    }else{$result.message=$detection.Message}
    $result.fika=@{installed=($detection.Status -eq 'Detected');path=$detection.Path;enabled=[bool]$profile.EnableFikaHeadlessManager}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Fika' $eccSpan $eccFailed}
    }
}
function CurseForgeOptions([switch]$Optional) {
    $key=$request.desktopApiKey
    if(!$key){$key=$profile.CurseForgeApiKey}
    if(!$key){
        $settings=Local "$Root\Config\Settings.json"
        if([IO.File]::Exists($settings)){
            $key=(ConvertFrom-Json -InputObject ([Ecc.ConfigFiles]::Read($settings,$null)).Text).CurseForgeApiKey
        }
    }
    if($key -isnot [string] -or $key -notmatch '\A[!-~]{1,512}\z'){
        if($Optional){return $null}
        # Distinguish missing local setup from an HTTP rejection. No provider
        # call was made here, and the credential must never enter the reply.
        $script:toolReason='tool.curseKey'
        Refuse 'Set a valid CurseForge API key on the host under Settings > CurseForge. Then retry this action.'
    }
    @{ApiBase='https://api.curseforge.com/v1';GameId=70216;ClassId=9137;ApiKey=$key}
}
function HAction($name,$options=@{}){
    $api=@{}
    if($name -in 'Search','Link','CheckMods','UpdateMod'){$api=CurseForgeOptions}
    $device=$name -eq 'ServerCheck'
    if($device){
        if(!('DesktopDevicePrompt' -as [type])){Initialize-HytaleWorker}
        $options.Prompt=[DesktopDevicePrompt]::new()
    }
    $renewed=$false
    while($true){
    try{
        if($jobState){$jobState.ThrowIfCancellationRequested()}
        if($jobState -and $name -in 'DownloaderReauthorize','DownloaderVersion','DownloaderCheck','DownloaderUpdate'){
            $jobState.Report($(if($name -eq 'DownloaderReauthorize'){'Checking downloader login'}else{'Checking downloader version'}),-1,0)
        }
        return Invoke-EccHytaleAction -Action $name -Profile $profile -Prefix $prefix -Parameters $options -Operation $jobState -Api $api -EccRoot $Root
    }catch{
        $ex=$_.Exception
        $cause=$ex.GetBaseException()
        if($device -and $cause.Data['Ecc.DownloaderFailure']){
            $exitCode=[int]$cause.Data['Ecc.DownloaderExit']
            # Only credential rejection during a version check may start a fresh login.
            # A failed renewal leaves the old login in place.
            if(!$request.maintenance -and !$renewed -and $cause.Data['Ecc.DownloaderFailure'] -eq 'refresh'){
                $renewed=$true
                [void](HAuthorize)
                $options.Prompt=[DesktopDevicePrompt]::new()
                continue
            }
            # Carry the provider step and numeric exit separately from any
            # downloader output, which may include an active approval code.
            $script:toolExit=$exitCode
            switch($cause.Data['Ecc.DownloaderFailure']){
                version {$script:toolReason='tool.version';Refuse 'No server version was recognized. Update the downloader and check again.'}
                network {$script:toolReason='tool.network';Refuse "Downloader network failure (exit $exitCode). Check connectivity and system time, then retry."}
                storage {$script:toolReason='tool.storage';Refuse "Downloader storage failure (exit $exitCode). Check free space and write access to the ECC Requirements folder."}
                {$_ -in 'authentication','refresh'} {$script:toolReason='tool.login';Refuse "Downloader login was rejected (exit $exitCode). Renew the downloader login and verify account access."}
                default {$script:toolReason='tool.exit';Refuse "Downloader exited with code $exitCode. Check downloader version, saved login and network access."}
            }
        }
        if($device -and $cause -is [TimeoutException]){Refuse 'Downloader timed out. Retry and complete any browser approval before it expires.'}
        if($device -and $cause -is [ComponentModel.Win32Exception]){Refuse 'Windows could not start the downloader. Check its path and executable permissions.'}
        while($ex){
            if($ex.Data['Ecc.HytaleModUpdate'].ReplacementReturned){
                Refuse 'Mod replacement completed but cleanup failed. Inspect recovery files and refresh before retrying.'
            }
            if($ex.Data['Ecc.HytaleActionRefresh']){Refuse 'Action returned but refresh failed. Inspect files before repeating any change.'}
            $rollback=$ex.Data['Ecc.HytaleAddOutcome']
            if($rollback){Refuse "Copy interrupted. Removed $($rollback.DeleteReturned) of $($rollback.CopiesReturned) completed copies. Inspect the interrupted file before retrying."}
            $ex=$ex.InnerException
        }
        if($jobState -and $jobState.IsCancellationRequested){Refuse 'Hytale cancellation requested. Check files before retrying.'}
        if($name -eq 'UpdateMod'){Refuse 'CurseForge update failed. Inspect the installed file and recovery copies before retrying. Check download permissions and file integrity.'}
        if($api.Count){Refuse "CurseForge $name failed. Check API access, project ID and network availability."}
        if($name -eq 'Configs'){Refuse 'No likely configuration folder was accessible for this mod.'}
        if($name -eq 'Add'){Refuse 'Check for duplicate names, unreadable files or malformed JARs.'}
        if($name -eq 'Toggle'){Refuse 'Mod could not be moved. Check destination collisions and permissions.'}
        if($name -eq 'DownloaderReauthorize'){Refuse 'Downloader login expired, was denied or interrupted. Check saved login before retrying.'}
        Refuse "Hytale $name failed. Check file access, downloader availability and credentials."
    }
    }
}
function Initialize-HytaleWorker {
    Add-Type -TypeDefinition @'
using System;
using System.Collections;
using System.Web.Script.Serialization;
public sealed class DesktopHytaleJob : IDisposable {
    readonly System.Threading.EventWaitHandle cancel;
    public DesktopHytaleJob(string job){cancel=System.Threading.EventWaitHandle.OpenExisting(@"Local\ECC-Hytale-"+Guid.Parse(job).ToString());}
    public void Dispose(){cancel.Dispose();}
    public bool IsCancellationRequested {get{return cancel.WaitOne(0);}}
    public void ThrowIfCancellationRequested(){if(IsCancellationRequested)throw new OperationCanceledException();}
    public void TraceDecision(string decision,long count){}
    string previous="";
    DateTime emitted;
    // Forward only fixed labels and numeric progress. Downloader text can include secrets.
    public void Report(string stage,long current,long total){
        switch(stage){
            case "Checking downloader login":case "Downloader login confirmed":case "Checking server version":
            case "Downloading server package":case "Checking downloader version":case "Downloader progress":
            case "Starting Hytale downloader":case "Extracting verified package":case "Installing verified files":
            case "Verified files installed":case "Reading installed mods":case "Reading Hytale mod metadata":break;
            default:
                if(stage.StartsWith("Checking linked mod ",StringComparison.Ordinal))stage="Checking linked mods";
                else if(stage.StartsWith("Downloading ",StringComparison.Ordinal))stage="Downloading package";
                else {
                    var match=System.Text.RegularExpressions.Regex.Match(stage,@"(?<!\d)(100|[0-9]{1,2})(?:\.\d+)?%");
                    if(!match.Success)return;
                    current=Int64.Parse(match.Groups[1].Value);total=100;stage="Downloader progress";
                }
                break;
        }
        if(previous==stage && current!=total && (DateTime.UtcNow-emitted).TotalMilliseconds<500)return;
        previous=stage;emitted=DateTime.UtcNow;
        Console.WriteLine("ECC-STAGE:"+stage+(total>0?" "+current+"/"+total:""));
        Console.Out.Flush();
    }
}
public sealed class DesktopDevicePrompt:Hashtable {
    public override void Clear(){base.Clear();sent=false;}
    public override object this[object key] {
        get{return base[key];}
        set{
            base[key]=value;
            if(base["Url"]==null)return;
            var url=base["Url"].ToString();
            var code=base["Code"] as string;
            var query=url.IndexOf("?user_code=",StringComparison.Ordinal);
            if(String.IsNullOrEmpty(code) && query>=0)code=url.Substring(query+11);
            if(String.IsNullOrEmpty(code) || code.Length<4 || code.Length>32 || sent)return;
            sent=true;
            var data=new {url=url,code=code};
            Console.WriteLine("ECC-AUTH:"+new JavaScriptSerializer().Serialize(data));
            Console.Out.Flush();
        }
    }
    private bool sent;
}
'@ -ReferencedAssemblies System.Web.Extensions
}
function HAuthorize {
    if(!('DesktopDevicePrompt' -as [type])){Initialize-HytaleWorker}
    $auth=HAction DownloaderReauthorize @{ConfirmReset=$true;Prompt=[DesktopDevicePrompt]::new()}
    if(!$auth.Success){Refuse 'Downloader authorization failed. Retry the device login.'}
    $auth
}
function Hytale {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    $reviewLease=$null
    try {

    if($operation -eq 'Hytale' -and $request.op -eq 'ServerUpdate'){
        Refuse 'Use the official Hytale downloader outside ECC to update server files, then refresh the installation.'
    }
    if($operation -eq 'Hytale' -and $request.op -eq 'Delete'){
        Refuse 'Remove the selected mod manually while the server is stopped, then refresh the installed list. ECC does not keep server backups.'
    }
    if($request.job){
        Initialize-HytaleWorker
        $jobState=[DesktopHytaleJob]::new($request.job)
    }
    $hyModule=Import-Module (Join-Path $modules HytaleManagement.psm1) -PassThru -DisableNameChecking
    foreach($child in 'HytaleServer.jar','Assets.zip','hytale-downloader-windows-amd64.exe','mods','mods_disabled','cf_mod_metadata.json','mod_notes.json','.hytale-downloader-credentials.json','.ecc-hytale-installed.json'){
        [void](Local "$folder\$child")
    }
    if($operation -eq 'Hytale' -and $request.op -eq 'SaveDownloader'){
        $profile.DownloaderPath=if($request.downloader){Local $request.downloader}else{''}
    }
    if($profile.DownloaderPath){
        $profile.DownloaderPath=Local $profile.DownloaderPath
        if([IO.Path]::GetFileName($profile.DownloaderPath) -ne 'hytale-downloader-windows-amd64.exe'){Refuse 'Select the Windows Hytale downloader in the saved profile.'}
    }
    $response=$null
    if($operation -eq 'Hytale'){
        $op=[string]$request.op
        if($op -in 'Add','Toggle','Delete','UpdateMod'){
            # The legacy Hytale window and Existing mods share this folder.
            # A disabled or removed file still has an owner and a restore path.
            . "$PSScriptRoot\ModProvider.ps1"
            $history=@(Get-EccModHistory -EccRoot $Root -GameRoot $folder -Prefix $prefix -Revision $stored.hash)
            if($history.Status -contains 'Interrupted'){Refuse 'Complete interrupted mod recovery before changing Hytale files.'}
            $reserved=Get-ModOwnership @{Policy=$policy;Game='Hytale';Folder=$folder} $history
            $claims=Get-EccLocalModClaims $Root $folder 'Hytale'
            foreach($path in $claims.Keys){
                if([IO.Path]::GetDirectoryName($path) -in "$folder\mods","$folder\mods_disabled"){
                    $reserved[[IO.Path]::GetFileName($path)]='local'
                }
            }
        }
        if($op -notin 'Files','DownloaderAuthStatus','DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','DownloaderReauthorize','Conflicts','Toggle','Notes','Add','Delete','Configs','OpenSelected','Folder','ModFolder','SaveDownloader','Search','Link','CheckMods','UpdateMod','MoreMods','ModPage'){Refuse 'Choose a supported Hytale action.'}
        if($op -in 'DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','DownloaderReauthorize','SaveDownloader'){
            if($op -eq 'DownloaderUpdate'){
                $exe=[Ecc.HytaleTransfers]::ManagedDownloader($Root,$folder)
                [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($exe))
            }else{
                $exe=[Ecc.HytaleTransfers]::DownloaderPath($Root,$folder,[string]$profile.DownloaderPath)
            }
            if(![IO.Directory]::Exists([IO.Path]::GetDirectoryName($exe))){Refuse 'The downloader folder is missing or inaccessible.'}
            if($op -notin 'SaveDownloader','DownloaderUpdate' -and ![IO.File]::Exists($exe)){Refuse 'Install the downloader first.'}
            try{
                # Profiles can share a downloader even when their game roots differ.
                $exeState=[Ecc.HytaleTransfers]::StateRoot($Root,$exe)
                [void][IO.Directory]::CreateDirectory($exeState)
                $exeLease=[IO.File]::Open((Local ([Ecc.HytaleTransfers]::Child($exeState,'executable.lock'))),'OpenOrCreate','ReadWrite','None')
                [Ecc.HytaleTransfers]::ValidateSingleLink($exeLease)
            }
            catch{Refuse 'The downloader is busy or its folder cannot be written.'}
        }
        # The agent review is tied to these executable bytes. Keep the file
        # read-only until the last downloader invocation finishes.
        if($request.maintenance -and $null -ne $request.downloaderReview){
            $path=[Ecc.HytaleTransfers]::DownloaderPath($Root,$folder,[string]$profile.DownloaderPath)
            try{
                $reviewLease=[IO.File]::Open($path,'Open','Read','Read')
                if(!$reviewLease.Length -or $reviewLease.Length -gt 256MB){Refuse 'Check the installed Hytale downloader size before requesting approval.'}
                $sha=[Security.Cryptography.SHA256]::Create()
                try{$actual=[BitConverter]::ToString($sha.ComputeHash($reviewLease)).Replace('-','')}finally{$sha.Dispose()}
            }catch{Refuse 'Cannot verify the Hytale downloader. Check the file and request a fresh review.'}
            if($op -eq 'Files'){$result.downloaderHash=$actual}
            else{
                Refuse 'A maintenance downloader review can only inspect the installed files.'
            }
        }
        if($op -eq 'SaveDownloader'){
            $guard=[IO.File]::Open((Local "$profiles\.ecc-create.lock"),'OpenOrCreate','ReadWrite','None')
            try{
                $saved=[Ecc.ConfigFiles]::SaveOwned($profiles,$stored.name,($profile|ConvertTo-Json -Depth 64),$stored.hash,65001,$true,$null)
                $result.profileRevision=$saved.Hash
            }finally{$guard.Dispose()}
            $response=@{Message='Downloader path saved.'}
        }elseif($op -eq 'Add'){
            $paths=@(foreach($source in $request.paths){
                $path=Local $source
                if(![IO.File]::Exists($path) -or $path -notmatch '\.jar$'){Refuse 'Select local JAR files.'}
                if($reserved.ContainsKey([IO.Path]::GetFileName($path))){Refuse 'This name is reserved by a managed mod. Use Existing mods or the pack update and recovery view.'}
                Assert-LocalModOwners $path $null -ImportSource
                $path
            })
            if(!$paths.Count -or $paths.Count -gt 64){Refuse 'Select 1 to 64 local JAR files.'}
            $response=HAction Add @{Paths=$paths}
        }elseif($op -in 'Folder','ModFolder'){
            $target=if($op -eq 'Folder'){$folder}else{Local "$folder\mods"}
            if(![IO.Directory]::Exists($target)){Refuse 'Folder missing. Add a mod or check installation paths.'}
            Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('"'+$target+'"')
            $response=@{Message='Open requested.'}
        }elseif($op -eq 'Search'){
            if($request.query -isnot [string] -or !$request.query.Trim() -or $request.query.Length -gt 128 -or $request.query -match '[\x00-\x1f]'){Refuse 'Enter a search term of 1 to 128 characters.'}
            $response=HAction Search @{Query=$request.query.Trim()}
            $result.projects=@(foreach($project in ($response.Data.Results | Select-Object -First 15)){
                $id=0
                if(![int]::TryParse([string]$project.id,[ref]$id) -or $id -lt 1){continue}
                $title=[string]$project.name
                $summary=[string]$project.summary
                @{projectId=$id;name=$title.Substring(0,[Math]::Min(160,$title.Length));summary=$summary.Substring(0,[Math]::Min(512,$summary.Length))}
            })
        }elseif($op -eq 'CheckMods'){
            $response=HAction CheckMods
            $result.failedChecks=$response.Data.Failures.Count
            $eccFailed=$result.failedChecks -gt 0
        }elseif($op -eq 'MoreMods'){
            $result.openUrl='https://www.curseforge.com/hytale/server-mods'
            $response=@{Message='Open requested.'}
        }elseif($op -in 'Toggle','Notes','Delete','OpenSelected','Configs','Link','UpdateMod','ModPage'){
            $before=(HAction Refresh).Data.Snapshot
            $rows=$before.Rows
            $matchesFound=@(foreach($row in $rows){
                $entry=[IO.FileInfo]::new((Local $row.FilePath))
                if((FileId $entry) -ceq $request.fileId){$row}
            })
            if($matchesFound.Count -ne 1){Refuse 'This mod changed or moved. Refresh the list.'}
            $mod=$matchesFound[0]
            if($op -in 'Toggle','Delete','UpdateMod' -and $reserved.ContainsKey($mod.FileName)){
                Refuse 'This file belongs to a managed mod. Use Existing mods or the pack update and recovery view.'
            }
            if($op -eq 'Notes' -and ($request.notes -isnot [string] -or $request.notes.Length -gt 4096)){Refuse 'Use up to 4096 characters for mod notes.'}
            if($op -eq 'ModPage'){
                $url=[string]$before.Metadata[$mod.FileName].WebsiteUrl
                if($url -cnotmatch '\Ahttps://www\.curseforge\.com/hytale/(server-mods|mods)/[a-zA-Z0-9_-]+/?\z'){Refuse 'Link or check this mod to obtain a valid CurseForge page.'}
                $result.openUrl=$url.TrimEnd('/')
                $response=@{Message='Open requested.'}
            }elseif($op -eq 'OpenSelected'){
                Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('/select,"'+(Local $mod.FilePath)+'"')
                $response=@{Message='Selected in Explorer.'}
            }else{
                $options=@{FileName=$mod.FileName;Status=$mod.Status;Text=$request.notes;DisplayName=$mod.DisplayName}
                if($op -eq 'Link'){
                    $id=0
                    if([string]$request.projectId -notmatch '\A[1-9][0-9]{0,9}\z' -or ![int]::TryParse([string]$request.projectId,[ref]$id)){Refuse 'Enter a positive CurseForge project ID.'}
                    $options.ProjectId=$id
                }
                if($op -eq 'UpdateMod'){
                    $linkedId=[string]$before.Metadata[$mod.FileName].ProjectId
                    if(!$linkedId){Refuse 'Link this mod to a CurseForge project first.'}
                    if($linkedId -cne [string]$request.projectId){Refuse 'Project link changed. Refresh and confirm this mod again.'}
                    $options.ConfirmedProject=[int]$linkedId
                    $options.ReservedMods=$reserved
                    $options.ConfirmedWriteTime=[IO.File]::GetLastWriteTimeUtc($mod.FilePath).Ticks
                }
                if($op -eq 'Toggle'){
                    $options.ConfirmedReviewHash=Get-ReviewedModContent $mod.FilePath $request.reviewHash
                }
                if($op -in 'Delete','UpdateMod'){
                    if($request.reviewHash -isnot [string] -or $request.reviewHash -cnotmatch '\A[A-F0-9]{64}\z' -or
                       (Get-ReviewedModContent $mod.FilePath) -cne $request.reviewHash){
                        Refuse 'This mod changed or moved. Refresh the list.'
                    }
                    $options.ConfirmedReviewHash=$request.reviewHash
                }
                $response=HAction $op $options
                if($op -eq 'Configs'){Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('"'+(Local $response.Data.Path)+'"')}
            }
        }elseif($op -eq 'DownloaderReauthorize'){
            $response=HAuthorize
        }else{
            $response=HAction $op
        }
    }
    try{
    $snapshot=$response.Data.Snapshot
    if(!$snapshot){$snapshot=(HAction Refresh).Data.Snapshot}
    $login=HAction DownloaderAuthStatus
    $flags=@{}
    foreach($item in $snapshot.FileStatus.Data.Items){$flags[$item.Name]=[bool]$item.Exists}
    $result.hytale=@{downloader=$flags.Downloader;server=$flags['HytaleServer.jar'];assets=$flags['Assets.zip'];login=[bool]$login.Success;loginState=$login.Data.DownloaderLogin.State;folder=$folder;path=$snapshot.FileStatus.Data.DownloaderPath;all=$snapshot.FileStatus.Data.AllPresent}
    $reviewIndex=0
    foreach($row in $snapshot.Rows){
        $entry=[IO.FileInfo]::new((Local $row.FilePath))
        $meta=$snapshot.Metadata[$row.FileName]
        $current=$row.CFStatus -eq 'Linked' -and $meta.FileId -and $meta.FileId -eq $meta.LatestKnownFileId
        $result.files.Add(@{kind='mod';fileId=(FileId $entry);name=$row.FileName;folder=$entry.DirectoryName;size=$entry.Length;notes=[string]$snapshot.Notes[$row.FileName];enabled=($row.Status -eq 'Enabled');version=$row.Version;link=$row.CFStatus;projectId=$meta.ProjectId;current=$current})
        if($op -eq 'Files' -and (($request.reviewPage -and [math]::Floor($reviewIndex/60)+1 -eq $request.reviewPage) -or
           $result.files[-1].fileId -ceq $request.reviewFileId -or
           ($request.reviewUpdates -eq $true -and $meta.ProjectId -and !$current -and $row.CFStatus -ne 'Check failed'))){
            $result.files[-1].reviewHash=Get-ReviewedModContent $entry.FullName
        }
        $reviewIndex++
    }
    $result.message=if(!$response){$snapshot.FileStatus.Message}
        elseif($op -in 'DownloaderVersion','DownloaderCheck'){
            $version=& $hyModule {param($text) _HVersion $text} $response.Message
            if($op -eq 'DownloaderCheck' -and $response.Message -match '(?i)up.to.date|no update|latest version already'){'Downloader is up to date.'}
            elseif($op -eq 'DownloaderCheck' -and $response.Message -match '(?i)update available|new version available'){'Downloader update available.'}
            elseif($version){"Downloader version $version. Update availability unknown."}else{'Downloader version or update status unavailable.'}
        }else{$response.Message}
    if($response.Data.RecoveryPath){$result.message+=" Recovery path: $($response.Data.RecoveryPath)"}
    }catch{
        if($response -and $op -in 'DownloaderUpdate','Add','Delete','Toggle','Notes','SaveDownloader','Link','UpdateMod','CheckMods'){
            Refuse 'Action returned but refresh failed. Inspect files before repeating any change.'
        }
        throw
    }
    }catch{$eccFailed=$_;throw}
    finally{
        if($reviewLease){$reviewLease.Dispose()}
        if($exeLease){$exeLease.Dispose()}
        if($jobState){$jobState.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Hytale' $eccSpan $eccFailed}
    }
}
try{
    $Root=Local $Root
    $profiles=Local "$Root\Profiles"
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    [void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$PSScriptRoot\Host\bin\Portable\Ecc.ProfileTypes.dll"))
    $manager=Import-Module "$modules\ProfileManager.psm1" -PassThru -DisableNameChecking
    $request=[Console]::In.ReadToEnd() | ConvertFrom-Json
    $script:reviewBytes=0L
    $prefix=([string]$request.prefix).ToUpperInvariant()
    $operation=[string]$request.operation
    if($prefix -notmatch '^[A-Z0-9_-]{1,32}$' -or $operation -cnotin 'Inspect','FikaPreference','Hytale','PzMod','SptMod','Mod','LocalMods'){Refuse 'Select a saved profile and game tool.'}
    if($operation -eq 'LocalMods' -and ($request.op -isnot [string] -or $request.op -cnotin 'List','Adopt','Disable','Enable','Remove','Restore')){
        Refuse 'Select a local mod action and review the saved profile.'
    }
    $lock=$null
    try{
        if($operation -ne 'Inspect' -and !($operation -eq 'Mod' -and $request.op -eq 'Identify') -and !($operation -eq 'SptMod' -and $request.op -in 'Search','Versions','Website') -and !($operation -eq 'PzMod' -and $request.op -in 'Search','Metadata','Details','Workshop','PreviewImport')){
            $lock=[IO.File]::Open((Local "$profiles\.ecc-game-tool-$prefix.lock"),'OpenOrCreate','ReadWrite','None')
        }
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
        $stored=Lookup
        $profile=$stored.profile
        $folder=Local $profile.FolderPath
        if(![IO.Directory]::Exists($folder)){Refuse 'The server folder is missing.'}
        # A game cannot own the ECC installation or its internal work tree.
        $workTree="$Root\Requirements\"
        if(("$Root\").StartsWith("$folder\",[StringComparison]::OrdinalIgnoreCase) -or
           ("$folder\").StartsWith($workTree,[StringComparison]::OrdinalIgnoreCase)){
            Refuse 'Choose a server folder separate from ECC and its Requirements folder.'
        }
        $game=& $manager {param($p) _GetKnownGameFromProfile $p} $profile
        # Only an explicitly bound profile can use its edition-specific local
        # reference editor. Keep Java and general provider operations separate.
        $editionInventory=$profile.EditionId -in 'bed','ase','asa'
        if($editionInventory -and $operation -notin 'Inspect','LocalMods'){
            Refuse 'Only local inventory is available in this view. Choose Existing files for supported reference changes. Provider actions are unavailable for this edition.'
        }
        # Older profiles can share game IDs. Do not run the Java provider or
        # treat an ARK server as another adapter on the strength of a label.
        if(!$editionInventory -and $operation -in 'Inspect','Mod','LocalMods'){
            $entry=[IO.Path]::GetFileName(([string]$profile.Executable).Trim().Trim('"'))
            if($game -eq 'Minecraft' -and ($entry -eq 'bedrock_server.exe' -or
                [IO.File]::Exists((Local "$folder\bedrock_server.exe")) -or
                ([IO.Directory]::Exists((Local "$folder\behavior_packs")) -and [IO.Directory]::Exists((Local "$folder\resource_packs"))))){
                Refuse 'Bedrock packs need a separate setup. Keep them outside the Java mods folder and use the publisher instructions for the matching Bedrock build.'
            }
            if($operation -eq 'Mod' -and $entry -in 'ShooterGameServer.exe','ArkAscendedServer.exe'){
                Refuse 'ARK mod management requires a verified edition. Check the executable in Profile Editor before reviewing Workshop references for Evolved or CurseForge references for Ascended.'
            }
        }
        if($operation -eq 'SptMod' -and ($game -ne 'SPT' -or $request.op -cnotin 'List','Website','Search','Versions','Download','PreviewInstall','Install','Enable','Disable')){Refuse 'Choose a saved SPT profile and a supported mod action.'}
        if($operation -eq 'PzMod' -and ($game -ne 'ProjectZomboid' -or $request.op -cnotin 'Enable','Disable','Uninstall','Workshop','Search','Metadata','Details','Add','PreviewImport','Import')){Refuse 'Choose a Project Zomboid mod action.'}
        if(($operation -eq 'FikaPreference' -and $game -ne 'SPT') -or ($operation -eq 'Hytale' -and $game -ne 'Hytale')){Refuse 'This tool does not match the selected game.'}
        # Check the saved launcher under the profile lock, before staging or changing files.
        $modWrite=($operation -eq 'LocalMods' -and $request.op -ne 'List') -or
            ($operation -eq 'Mod' -and $request.op -in 'Apply','Restore','Manage') -or
            ($operation -eq 'SptMod' -and $request.op -in 'Download','Install','Enable','Disable') -or
            ($operation -eq 'PzMod' -and $request.op -in 'Enable','Disable','Uninstall','Add','Import') -or
            ($operation -eq 'Hytale' -and $request.op -in 'Toggle','Notes','Add','Delete','Link','CheckMods','UpdateMod')
        if($modWrite -or $operation -eq 'FikaPreference'){
            Assert-EccDesktopServerFiles $folder $profile.Executable $game {param($path) Local $path}
            if($modWrite -and !($operation -eq 'SptMod' -and $request.op -eq 'Download')){
                Assert-LocalModOwners $folder $request.activeProfiles
            }
        }
        $seen=@{}
        $result=@{game=$game;message='Read local game files.';files=[Collections.Generic.List[object]]::new();profileRevision=$stored.hash}
        if($editionInventory -or $operation -in 'Mod','LocalMods' -or ($game -eq 'Minecraft' -and $operation -eq 'Inspect') -or
           ($operation -eq 'PzMod' -and $request.op -in 'PreviewImport','Import') -or
           ($operation -eq 'Hytale' -and $request.op -in 'Add','Toggle','Delete','UpdateMod') -or
           ($operation -eq 'SptMod' -and $request.op -in 'PreviewInstall','Install','Enable','Disable','List')){
            . "$PSScriptRoot\LocalGuards.ps1"
            . "$PSScriptRoot\ModStaging.ps1"
            . "$PSScriptRoot\ModTransaction.ps1"
            if($game -eq 'SPT'){. "$PSScriptRoot\SptMods.ps1"}
            $policy=@{EccRoot=$Root;Prefix=$prefix;Revision=$stored.hash
                CanApply={ $lock -and $lock.CanWrite -and (Lookup).hash -ceq $stored.hash }}
            if($game -eq 'SPT' -and $modWrite){
                $clientRoot=(Get-EccSptRoots $profile).ClientRoot
                if($clientRoot -and $clientRoot -ne $folder){Assert-LocalModOwners $clientRoot $request.activeProfiles}
            }
        }
        if($operation -eq 'LocalMods'){
            $policy.Game=$game
            if($modWrite -and ($request.confirmed -isnot [bool] -or !$request.confirmed -or $request.keys -isnot [array] -or
                !$request.keys.Count -or $request.keys.Count -gt 512)){
                Refuse 'Review and confirm between one and 512 existing entries first.'
            }
            if($game -eq 'SPT' -and $modWrite){
                $sptRoots=Get-EccSptRoots $profile
                Assert-EccSptStopped $sptRoots
                $policy.CanApply={Assert-EccSptStopped $sptRoots; $lock -and $lock.CanWrite -and (Lookup).hash -ceq $stored.hash}
            }
            if($game -eq 'Ark' -and !$editionInventory){Refuse 'Verify the ARK server executable in Profile Editor before managing mods.'}
            $modLoader=$game -eq 'Terraria' -and !$profile.EditionId -and
                [IO.Path]::GetFileName([string]$profile.Executable) -match '^(?:tModLoaderServer\.exe|start-tModLoaderServer\.bat)$'
            if(!$modLoader -and ($editionInventory -or $game -in 'Terraria','Rust')){
                & $manager {param($p) Assert-EccEditionIdentity $p} $profile
            }
            $result=if($editionInventory){Invoke-EccEditionMods $policy $profile $folder $request}
                else{Invoke-EccLocalMods $policy $profile $folder $request}
            $result.profileRevision=$stored.hash
            $null=Lookup
        }elseif($editionInventory){
            & $manager {param($p) Assert-EccEditionIdentity $p} $profile
            $result.editionMods=Get-EditionMods $profile $game $folder $result.files
            $result.message=$result.editionMods.message
            $null=Lookup
        }elseif($operation -eq 'Mod'){
            if($game -notin 'Minecraft','Hytale','SPT' -or $request.op -cnotin 'History','Restore','Search','Versions','Plan','Apply','Manage','Identify' -or
               ($request.op -eq 'Manage' -and $game -ne 'Minecraft') -or
               ($game -eq 'SPT' -and $request.op -notin 'History','Restore')){Refuse 'Choose a supported mod action for this profile.'}
            . "$PSScriptRoot\ModProvider.ps1"
            $modCancel=$null
            try{
                if($request.op -in 'Plan','Apply' -and $request.job){
                    $modCancel=[Threading.EventWaitHandle]::OpenExisting('Local\ECC-Mod-'+[guid]::ParseExact($request.job,'D').ToString())
                    $policy.Cancelled={ $modCancel.WaitOne(0) }
                    $policy.Progress={param($label,$done,$total) [Console]::WriteLine("ECC-STAGE:$label $done/$total")}
                }
                $previewSearch=$request.op -eq 'Identify' -or ($request.op -eq 'Search' -and $request.automatic -is [bool] -and $request.automatic)
                if($request.op -notin 'History','Restore','Manage'){$policy.Api=CurseForgeOptions -Optional:$previewSearch}
                if($request.manual -is [bool] -and $request.manual -and $request.op -in 'Plan','Apply'){
                    $policy.ManualJar=Local $request.localJar
                    Assert-LocalModOwners $policy.ManualJar $null -ImportSource
                }
                if($previewSearch -and !$policy.Api){
                    $result=@{items=@();needsKey=$true;more=$false}
                }else{
                    $result=Invoke-EccModProvider $request $policy $game $folder $profile
                }
            }catch [OperationCanceledException]{
                $result=@{cancelled=$true;message='Mod operation cancelled. Check Downloads for the final state.'}
            }finally{if($modCancel){$modCancel.Dispose()}}
        }else{switch($game){
            Minecraft {
                if($operation -ne 'Inspect'){Refuse 'Minecraft mod inventory is read-only.'}
                $inventoryClock=[Diagnostics.Stopwatch]::StartNew()
                $inventoryFailed=$true
                try{
                    $mods=Local "$folder\mods"
                    . "$PSScriptRoot\MinecraftInventory.ps1"
                    $result.minecraft=Get-MinecraftInventory $folder $policy
                    foreach($row in $result.minecraft.mods){$result.files.Add($row+@{kind='mod';folder=$mods})}
                    $inventoryFailed=$false
                }finally{
                    Complete-EccSpan 'MinecraftInventory' $inventoryClock $inventoryFailed
                }
            }
            SPT {
                if($operation -ne 'SptMod'){Fika;break}
                if($request.op -eq 'Website'){$result.message='Opening The Forge.';break}
                . "$PSScriptRoot\SptForge.ps1"
                if($request.op -in 'Search','Versions'){
                    try{$result.forge=Invoke-SptForge $request}
                    catch{Refuse 'The Forge catalog could not be read. Check your connection and retry the search or release list.'}
                    break
                }
                $forgeCaches=@(Get-SptForgeCaches $Root $prefix -ReadOnly:($request.op -ne 'Download') -Inventory:($request.op -in 'List','Enable','Disable'))
                $selectedCache=$cacheRoot=$forgeCaches[0]
                if($request.op -in 'Download','PreviewInstall','Install'){
                    foreach($value in $request.modId,$request.versionId){if("$value" -notmatch '^[1-9]\d{0,12}\z'){Refuse 'Select a valid Forge release.'}}
                    if($request.op -eq 'Download'){
                        Publish-SptForgeDownload $request $cacheRoot
                        $result.message='Downloaded. Review the release before installing.'
                    }else{
                        foreach($selectedCache in $forgeCaches){
                            $zip=Local "$selectedCache\$($request.modId)-$($request.versionId).zip"
                            if([IO.File]::Exists($zip)){break}
                        }
                        $meta=Read-SptDownloadReceipt $zip $request.modId $request.versionId
                        $policy.Digest=$meta.hash
                        $policy.SptConstraint=$meta.spt
                        $policy.Required=@($meta.required|Where-Object {$_})
                        $policy.Fika=$meta.fika
                        $policy.Name=$meta.name
                    }
                }
                if($request.op -ne 'Download'){
                    $modCancel=$null
                    try{
                        if($request.op -in 'PreviewInstall','Install' -and $request.job){
                            $modCancel=[Threading.EventWaitHandle]::OpenExisting('Local\ECC-Mod-'+[guid]::ParseExact($request.job,'D').ToString())
                            $policy.Cancelled={ $modCancel.WaitOne(0) }
                            $policy.Timer=[Diagnostics.Stopwatch]::StartNew()
                            $policy.Progress={
                                param($label,$done,$total)
                                if($done -eq 0 -or $done -eq $total -or $policy.Timer.ElapsedMilliseconds -ge 250){
                                    [Console]::WriteLine("ECC-STAGE:$label $done/$total")
                                    $policy.Timer.Restart()
                                }
                            }
                        }
                        $sptClock=[Diagnostics.Stopwatch]::StartNew()
                        $sptFailed=$true
                        try{
                            $result.inventory=Invoke-SptMods $request $profile $selectedCache $policy
                            $sptFailed=$false
                        }finally{Complete-EccSpan 'Invoke-SptMods' $sptClock $sptFailed}
                        $result.message=$result.inventory.message
                    }catch [OperationCanceledException]{
                        $result.cancelled=$true
                        $result.message='SPT installation cancelled before publication. Installed mods are unchanged.'
                    }finally{if($modCancel){$modCancel.Dispose()}}
                }
                $listedDownloads=@{}
                $result.downloads=@(foreach($cachePath in $forgeCaches){
                    if(![IO.Directory]::Exists($cachePath)){continue}
                    foreach($item in [IO.DirectoryInfo]::new($cachePath).EnumerateFiles('*.zip')){
                        if($item.Name -match '^([1-9]\d{0,12})-([1-9]\d{0,12})\.zip$' -and !($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){
                            if($listedDownloads.ContainsKey($item.Name)){continue}
                            $listedDownloads[$item.Name]=$true
                            $row=@{modId=$Matches[1];versionId=$Matches[2];bytes=$item.Length}
                            try{
                                $meta=Read-SptDownloadReceipt $item.FullName $row.modId $row.versionId
                                $row.name=$meta.name;$row.version=$meta.version;$row.spt=$meta.spt
                            }catch{
                                $row.name='Missing download receipt'
                                $row.restricted=$true
                                $row.reason='Receipt missing, invalid or mismatched. Check the cached ZIP and receipt before downloading this release again.'
                            }
                            $row
                        }
                    }
                })
            }
            Hytale {Hytale}
            ProjectZomboid {
                if($operation -eq 'PzMod' -and $request.op -in 'Search','Metadata','Details','Add'){
                    . "$PSScriptRoot\PzMarket.ps1"
                    if($request.op -eq 'Metadata'){
                        $result.items=@(Get-PzMetadata -WorkshopIds $request.workshopIds)
                        $result.message='Read Workshop metadata.'
                        break
                    }
                    if($request.op -eq 'Search'){
                        $result.market=Search-PzMarket -Request $request
                        $result.message='Steam Workshop search complete.'
                        break
                    }
                    # The host pins the reviewed item so confirmation never silently
                    # swaps IDs or repeats the public Steam queries.
                    $item=if($request.op -eq 'Add' -and $request.reviewedItem){$request.reviewedItem}else{Get-PzMarketItem -WorkshopId $request.workshopId}
                    if($request.op -eq 'Details'){
                        $result.item=$item
                        $result.message='Read Steam Workshop item details.'
                        break
                    }
                }
                if($operation -eq 'PzMod' -and $request.op -eq 'Workshop'){
                    if([string]$request.workshopId -cnotmatch '\A[1-9][0-9]{0,19}\z'){Refuse 'Missing Steam Workshop ID.'}
                    $result.openUrl='https://steamcommunity.com/sharedfiles/filedetails/?id='+$request.workshopId
                    $result.message='Opened Steam Workshop.'
                    break
                }
                . "$PSScriptRoot\PzWorkshop.ps1"
                $inventory=Get-PzInventory -Profile $profile -Folder $folder
                if($modWrite -and $inventory.configPath){
                    $targets=@([IO.Path]::GetDirectoryName((Local $inventory.configPath)))
                    if($profile.LaunchArgs -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
                        $targets+=Local ([IO.Path]::Combine($folder,($Matches[1]+$Matches[2])))
                    }
                    if($targets -match '(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)(?:[\\/]|$)'){
                        Refuse 'Select the active server INI and cache outside backup or archive folders.'
                    }
                    foreach($target in $targets){Assert-LocalModOwners $target $request.activeProfiles}
                }
                if($operation -eq 'PzMod'){
                    . "$PSScriptRoot\PzChanges.ps1"
                    $null=Lookup
                    if($request.op -in 'PreviewImport','Import'){
                        . "$PSScriptRoot\PzImport.ps1"
                        Assert-LocalModOwners (Local $request.importPath) $null -ImportSource
                        $change=Import-PzLocal -Profile $profile -Folder $folder -Inventory $inventory -Request $request -EccRoot $Root
                        if($request.op -eq 'PreviewImport'){
                            $result.item=$change
                            $result.message='Review the selected local mod.'
                            break
                        }
                    }elseif($request.op -eq 'Add'){
                        if([string]$item.workshopId -cne [string]$request.workshopId){Refuse 'Steam Workshop returned a different item.'}
                        foreach($dependency in $item.dependencies){
                            if($dependency -notin @($inventory.mods|Where-Object subscribed|ForEach-Object workshopId)){Refuse "Add required Workshop item $dependency first."}
                        }
                        $change=Add-PzSelection -Inventory $inventory -Request $request -Rows $item.mods -WorkshopId $item.workshopId
                    }else{
                        $change=Set-PzMod -Inventory $inventory -Request $request
                    }
                    $result.message=$change.message
                    $inventory=Get-PzInventory -Profile $profile -Folder $folder
                }
                $result.pz=$inventory
                foreach($mod in $inventory.mods){
                    if($mod.installed){$result.files.Add(@{kind='mod';name=$mod.name;folder=$mod.folder})}
                }
            }
            Valheim {
                $base=$folder
                if($profile.LaunchArgs -match '(?i)(?:^|\s)-savedir\s+(?:"([^"]+)"|(\S+))'){
                    $base=Local ([IO.Path]::Combine($folder,($Matches[1]+$Matches[2])))
                }
                AddListing "$base\worlds_local" save '\.db$'
                AddListing "$base\worlds" save '\.db$'
            }
            Satisfactory {
                AddListing "$folder\FactoryGame\Saved\SaveGames" save '\.sav$' 2
            }
            default {Refuse 'Open this tool from its matching game profile.'}
        }}
        $result.elapsedMs=$clock.ElapsedMilliseconds
        $reply=@{ok=$true;result=$result}
    }finally{
        if($script:disabledSettingsMutex){
            $script:disabledSettingsMutex.ReleaseMutex()
            $script:disabledSettingsMutex.Dispose()
            $script:disabledSettingsMutex=$null
        }
        if($lock){$lock.Dispose()}
    }
}catch{
    $reason=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{"Game tool failed at line $($_.InvocationInfo.ScriptLineNumber). Check local files, permissions and game status before retrying."}
    if($operation -eq 'Mod' -and $_.Exception -is [IO.InvalidDataException] -and $_.Exception.Data['Ecc.ModReason']){
        $script:toolReason=$_.Exception.Data['Ecc.ModReason']
    }
    $reply=@{ok=$false;error=$reason;toolReason=$script:toolReason;toolExit=$script:toolExit}
}
$reply.work=$script:eccWork
$reply.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$reply.setupMs=$eccSetupMs
[Console]::WriteLine((ConvertTo-Json -InputObject $reply -Depth 8 -Compress))
