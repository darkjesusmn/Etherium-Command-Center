# Local metadata only. No scripts or JARs are executed during discovery.
function Read-MinecraftMarker($Path,[switch]$PlainText){
    $file=[IO.File]::OpenRead((LocalPath $Path))
    try{
        [Ecc.ModStageIO]::EnsureRegular($file)
        if($file.Length -gt 2MB){Refuse 'The pack marker is too large. Check the Minecraft server folder.'}
        $reader=[IO.StreamReader]::new($file)
        try{
            $text=$reader.ReadToEnd()
            if($PlainText){return $text}
            if($text -notmatch '^\s*\{'){return}
            try{return ($text|ConvertFrom-Json -ErrorAction Stop)}
            catch [ArgumentException]{throw [IO.InvalidDataException]::new('Invalid Minecraft pack manifest JSON.')}
        }finally{$reader.Dispose()}
    }finally{$file.Dispose()}
}
function Test-MinecraftPackId($Value){
    return (($Value -is [int] -or $Value -is [long] -or $Value -is [string]) -and
        "$Value" -match '\A[1-9][0-9]{0,9}\z' -and [long]$Value -le [int]::MaxValue)
}
function Get-MinecraftPackLabel([string]$Label,[string[]]$ExcludedVersions=@()){
    # Keep a pack's publisher label separate from game and loader versions.
    $label=$Label -replace '(?i)\.zip$','' -replace '^server[-_ ]+pack[-_ ]+',''
    $version=''
    if($label -match '^(.+?)[-_ ]+v?(\d+(?:\.\d+){1,4}[a-z]?\d*)$'){
        $label=$Matches[1]
        $version=$Matches[2]
        if($ExcludedVersions -contains $version -or $label -match '(?:^|[-_ ])(?:mc|minecraft|forge|neoforge|fabric|quilt|loader|java)$'){
            $version=''
            $label=$label -replace '[-_ ]+(?:mc|minecraft|forge|neoforge|fabric|quilt|loader|java)$',''
        }
    }
    return @{name=($label -replace '[-_ ]+',' ').Trim();version=$version}
}
function Read-MinecraftVariables($Path){
    # Do not evaluate batch/shell syntax or return arbitrary variables to the UI.
    $values=@{}
    $text=Read-MinecraftMarker $Path -PlainText
    foreach($line in $text.Split([char]10)){
        if($line -match '^\s*(MINECRAFT_VERSION|MODLOADER|MODLOADER_VERSION)\s*=\s*"?([a-z0-9._+-]{1,64})"?\s*$'){
            $key=$Matches[1];$value=$Matches[2]
            if($values.ContainsKey($key) -and $values[$key] -ne $value){return @{}}
            $values[$key]=$value
        }
    }
    return $values
}
function Read-MinecraftJar($Path,[switch]$Launcher){
    $file=$zip=$null
    $info=@{loader='';version='';side='Unknown'}
    try{
        $file=[IO.File]::OpenRead((LocalPath $Path))
        [Ecc.ModStageIO]::EnsureRegular($file)
        if(!$file.Length -or $file.Length -gt 1GB){return $info}
        # Bound central-directory allocation on arbitrary local files.
        $crcs=[Ecc.ModStageIO]::JarDirectoryCrcs($file)
        $file.Position=0
        $zip=[IO.Compression.ZipArchive]::new($file,'Read',$true)
        if(!$Launcher){
            foreach($pair in @(@('META-INF/neoforge.mods.toml','NeoForge'),@('META-INF/mods.toml','Forge'),@('mcmod.info','Forge'))){
                if($zip.GetEntry($pair[0])){$info.loader=$pair[1];break}
            }
        }
        $names=if($Launcher){'META-INF/MANIFEST.MF';'version.json'}else{'fabric.mod.json';'quilt.mod.json'}
        foreach($name in $names){
            $entry=$zip.GetEntry($name)
            if(!$entry -or !$entry.Length -or $entry.Length -gt 128KB){continue}
            $source=$entry.Open()
            try{$text=[Ecc.ModStageIO]::ReadDescriptor($source,$entry.Length,$crcs[$zip.Entries.IndexOf($entry)])}finally{$source.Dispose()}
            if($name -eq 'META-INF/MANIFEST.MF'){
                if($text -match '(?im)^Main-Class:\s*net\.fabricmc\.'){$info.loader='Fabric'}
                elseif($text -match '(?im)^Main-Class:\s*org\.quiltmc\.'){$info.loader='Quilt'}
                elseif($text -match '(?im)^Main-Class:\s*net\.minecraft\.(?:bundler|server)\.'){$info.loader='Vanilla'}
                continue
            }
            $json=$text|ConvertFrom-Json -ErrorAction Stop
            if($Launcher){
                if($json.id -match '^\d+\.\d+(?:\.\d+)?$'){$info.version=[string]$json.id}
            }else{
                if($name -eq 'fabric.mod.json'){$info.loader='Fabric';$v=$json.version;$envTag=$json.environment}
                else{$info.loader='Quilt';$v=$json.quilt_loader.version;$envTag=$json.minecraft.environment}
                if($v -is [string] -and $v -match '^[a-z0-9._+-]{1,64}$'){$info.version=$v}
                if($envTag -eq 'client'){$info.side='Client'}elseif($envTag -eq 'server'){$info.side='Server'}elseif($envTag -eq '*'){$info.side='Both'}
            }
        }
    }catch{
        # An unreadable manual file stays visible without a provider attribution.
        $info.unreadable=$true
    }finally{if($zip){$zip.Dispose()};if($file){$file.Dispose()}}
    return $info
}
function Get-MinecraftLayout($Folder,$Policy=$null){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        Add-Type -AssemblyName System.IO.Compression
        $loaders=@{};$versions=@{};$loaderVersions=@{};$vanilla=$false
        $result=@{loader='Unknown';version='';loaderVersion='';packName='';packNameSource='';packVersion='';packVersionSource=''
            packProjectId='';packFileId='';protectedPack=$false}
        $leaf=[IO.DirectoryInfo]::new($Folder).Name
        $vars=@{}
        $variables=LocalPath "$Folder\variables.txt"
        if([IO.File]::Exists($variables)){$vars=Read-MinecraftVariables $variables}
        $launch=[IO.File]::Exists((LocalPath "$Folder\run.bat")) -or [IO.File]::Exists((LocalPath "$Folder\start.bat"))
        $namedPack=$leaf -match '^server[-_ ]+pack[-_ ]+\S'
        $result.protectedPack=[bool]($namedPack -or ($launch -and $vars.MODLOADER -and $vars.MINECRAFT_VERSION))
        if($vars.MINECRAFT_VERSION -match '^1\.\d+(?:\.\d+)?$'){$versions[$vars.MINECRAFT_VERSION]=$true}
        foreach($marker in 'manifest.json','minecraftinstance.json','modrinth.index.json','pack.toml','server-setup-config.yaml'){
            $path=LocalPath "$Folder\$marker"
            if(![IO.File]::Exists($path)){continue}
            $result.protectedPack=$true
            if($marker -notmatch '\.json$'){continue}
            $markerClock=[Diagnostics.Stopwatch]::StartNew()
            $markerFailed=$false
            try{
                $data=Read-MinecraftMarker $path
                if($null -eq $data -or $data -isnot [pscustomobject]){throw [IO.InvalidDataException]::new('Expected a Minecraft pack manifest object.')}
            }catch{$markerFailed=$_;continue}
            finally{if($script:eccWork){Complete-EccSpan 'Read-MinecraftMarker' $markerClock $markerFailed}}
            $name=$data.name
            $packVersion=$data.version
            if($marker -eq 'minecraftinstance.json'){
                $installed=$data.installedModpack
                $packVersion=$installed.version
                if($installed.name){$name=$installed.name}
                # Never take IDs from individual mods or assemble a pair across markers.
                if($installed -is [pscustomobject] -and (Test-MinecraftPackId $installed.addonID) -and (Test-MinecraftPackId $installed.fileID)){
                    $result.packProjectId=[string]$installed.addonID
                    $result.packFileId=[string]$installed.fileID
                    $result.packConflict=[bool](($result.packVersion -and $installed.version -and $result.packVersion -ne $installed.version) -or
                        ($result.packName -and $installed.name -and $result.packName -ne $installed.name))
                }
            }elseif($marker -eq 'modrinth.index.json'){$packVersion=$data.versionId}
            # First valid field wins in marker priority order, with folder hints last.
            if(!$result.packName -and $name -is [string] -and $name -match '\A[^\x00-\x1f]{1,128}\z' -and $name.Trim()){
                $result.packName=$name.Trim()
                $result.packNameSource=$marker
            }
            if(!$result.packVersion -and $packVersion -is [string] -and $packVersion -match '\A[a-z0-9._+-]{1,64}\z'){
                $result.packVersion=$packVersion
                $result.packVersionSource=$marker
            }
            foreach($v in $data.minecraft.version,$data.dependencies.minecraft,$data.gameVersion){
                if($v -is [string] -and $v -match '^\d+\.\d+(\.\d+)?$'){$versions[$v]=$true}
            }
            # A pack declares requirements. Only local launch files identify an installed loader.
        }
        foreach($loader in 'Forge','NeoForge'){
            $lib=if($loader -eq 'Forge'){'net\minecraftforge\forge'}else{'net\neoforged\neoforge'}
            $dir=LocalPath "$Folder\libraries\$lib"
            if(![IO.Directory]::Exists($dir)){continue}
            $count=0
            foreach($sub in [IO.DirectoryInfo]::new($dir).EnumerateDirectories()){
                if(++$count -gt 128){Refuse 'Too many Minecraft loader versions. Review the server folder.'}
                $argsPath=LocalPath "$($sub.FullName)\win_args.txt"
                $declared=$launch -and $vars.MODLOADER -eq $loader -and $vars.MODLOADER_VERSION -match '^\d+(?:\.\d+){1,4}$' -and
                    $vars.MINECRAFT_VERSION -match '^1\.\d+(?:\.\d+)?$' -and $sub.Name -eq "$($vars.MINECRAFT_VERSION)-$($vars.MODLOADER_VERSION)"
                if(![IO.File]::Exists($argsPath) -and !$declared){continue}
                $loaders[$loader]=$true
                if($sub.Name -match '^(1\.\d+(?:\.\d+)?)-(.+)$'){
                    $versions[$Matches[1]]=$true
                    $build=$Matches[2]
                    if($build -match '^\d+(?:\.\d+){1,4}$'){$loaderVersions[$build]=$true}
                }
                elseif($loader -eq 'NeoForge' -and $sub.Name -match '^(2[01])\.(\d{1,3})\.\d+(?:-beta)?$'){
                    $loaderVersions[$sub.Name]=$true
                    $v='1.'+$Matches[1];if([int]$Matches[2]){$v+='.'+$Matches[2]};$versions[$v]=$true
                }
            }
        }
        $seen=0
        foreach($item in [IO.DirectoryInfo]::new($Folder).EnumerateFiles('*.jar')){
            if(++$seen -gt 128){Refuse 'Too many root JARs. Review the server folder.'}
            if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
            if($item.Name -notmatch '^(?:minecraft[._-]?server|server|forge|neoforge|fabric-server|quilt-server)[a-z0-9._+-]*\.jar$'){continue}
            $jar=Read-MinecraftJar $item.FullName -Launcher
            if($jar.loader -eq 'Vanilla'){$vanilla=$true}
            elseif($jar.loader){$loaders[$jar.loader]=$true}
            if($jar.version){$versions[$jar.version]=$true}
            if($item.Name -match '^(fabric|quilt)-server-(?:mc\.)?(1\.\d+(?:\.\d+)?)(?:-|\.jar$)' -and $jar.loader){$versions[$Matches[2]]=$true}
        }
        if($loaderVersions.Count -eq 1){$result.loaderVersion=@($loaderVersions.Keys)[0]}
        if($loaders.Count -gt 1 -or $versions.Count -gt 1 -or $loaderVersions.Count -gt 1 -or ($loaders.Count -and $vars.MODLOADER -and !$loaders.ContainsKey($vars.MODLOADER))){
            $result.loader='Mixed';$result.loaderVersion=''
        }
        elseif($loaders.Count){$result.loader=@($loaders.Keys)[0]}
        elseif($vanilla){$result.loader='Vanilla'}
        if($versions.Count -eq 1){$result.version=@($versions.Keys)[0]}
        $receipt=LocalPath "$Folder\ECC-Pack.json"
        if([IO.File]::Exists($receipt)){
            $result.protectedPack=$true
            try{
                $pack=Read-MinecraftMarker $receipt
                if("$($pack.projectId)" -notmatch '^[1-9][0-9]{0,9}\z' -or "$($pack.fileId)" -notmatch '^[1-9][0-9]{0,9}\z' -or
                    !$pack.name -or !$pack.version -or $pack.name -isnot [string] -or $pack.version -isnot [string] -or
                    $pack.name.Length -gt 200 -or $pack.version.Length -gt 200 -or ($pack.name+$pack.version) -match '[\p{Cc}\p{Cf}]' -or
                    ($result.packProjectId -and $result.packProjectId -ne "$($pack.projectId)")){
                    throw 'Check the recorded Minecraft pack identity.'
                }
                $result.packName=$pack.name
                $result.packVersion=$pack.version
                $result.packProjectId="$($pack.projectId)"
                $result.packFileId="$($pack.fileId)"
                $result.packNameSource=$result.packVersionSource='ECC-Pack.json'
            }catch{$result.packConflict=$true}
        }
        # Prefer the latest committed pack record. A reverted row falls back to
        # the preceding release or the original read-only game marker.
        if($Policy.EccRoot -and $Policy.Prefix -and $Policy.Revision){
            $store=Get-EccModStore $Policy.EccRoot $Policy.Prefix $Policy.Revision
            $scope=Get-EccModScope $Policy.EccRoot $Folder
            $history=Read-EccModIndex $store
            for($n=$history.Rows.Count-1;$n -ge 0;$n--){
                $row=$history.Rows[$n]
                if($row.Scope -ne $scope -or $row.Kind -ne 'MinecraftPack' -or $row.PackId -notlike 'active-*' -or $row.Status -ne 'Installed'){continue}
                $pack=$row.Packages[0]
                if(!$pack.PackVersion){break}
                $result.protectedPack=$true
                if($row.PackId -cne "active-$($pack.ProjectId)" -or ($result.packProjectId -and $result.packProjectId -ne "$($pack.ProjectId)")){
                    $result.packConflict=$true
                    break
                }
                $result.packName=$pack.Name
                $result.packVersion=$pack.PackVersion
                $result.packFileId="$($pack.FileId)"
                $result.packProjectId="$($pack.ProjectId)"
                $result.packNameSource=$result.packVersionSource='ECC history'
                break
            }
        }
        if($result.protectedPack){
            $label=Get-MinecraftPackLabel $leaf -ExcludedVersions (@($versions.Keys)+@($loaderVersions.Keys)+@($vars.MODLOADER_VERSION))
            if(!$result.packName){$result.packName=$label.name;$result.packNameSource='folder'}
            if(!$result.packVersion -and $namedPack -and $label.version){
                $result.packVersion=$label.version
                $result.packVersionSource='folder'
            }
        }
        $failed=$false
        return $result
    }catch{$failed=$_;throw}
    finally{if($script:eccWork){Complete-EccSpan 'Get-MinecraftLayout' $timer $failed}}
}
function Assert-MinecraftLayout($Context){
    if($Context.Game -ne 'Minecraft' -or $Context.Packs){return}
    $layout=Get-MinecraftLayout $Context.Folder $Context.Policy
    if($layout.protectedPack){Refuse 'Existing pack detected. Use an independent server folder to preserve the current pack.'}
    if($layout.loader -eq 'Vanilla'){Refuse 'Vanilla cannot load mods. Configure a supported server loader before installing JARs.'}
    if($layout.loader -eq 'Mixed'){Refuse 'Conflicting Minecraft loaders or versions. Verify this installation before adding mods.'}
    if($layout.loader -ne 'Unknown' -and $layout.loader -ne $Context.Loader){Refuse 'Selected loader does not match the Minecraft server.'}
    if($layout.version -and $layout.version -ne $Context.Version){Refuse 'Selected game version does not match the Minecraft server.'}
}
function Get-MinecraftInventory($Folder,$Policy){
    $layout=Get-MinecraftLayout $Folder $Policy
    $mods=Local "$Folder\mods"
    $managed=@{}
    $seen=@{}
    foreach($record in (Get-EccModHistory -EccRoot $Policy.EccRoot -GameRoot $Folder -Kind Minecraft -Prefix $Policy.Prefix -Revision $Policy.Revision)){
        if($record.Status -ne 'Installed'){continue}
        foreach($package in $record.Packages){
            if(!$package.Path -or $seen.ContainsKey($package.ProjectId)){continue}
            $seen[$package.ProjectId]=$true
            if($package.State -eq 'Removed'){continue}
            $key=if($package.State -eq 'Disabled'){"$($package.Path).disabled"}else{$package.Path}
            if(!$managed.ContainsKey($key)){$managed[$key]=$package}
        }
    }
    $inventory=[Collections.Generic.List[object]]::new()
    if([IO.Directory]::Exists($mods)){
        foreach($file in ([IO.DirectoryInfo]::new($mods)).EnumerateFiles()){
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Name -notmatch '\.jar(?:\.disabled)?\z' -or $file.LinkType){continue}
            if($inventory.Count -ge 5000){Refuse 'Too many Minecraft JARs to return a complete inventory.'}
            $descriptor=Read-MinecraftJar $file.FullName
            $row=@{name=$file.Name;enabled=$file.Extension -eq '.jar';size=$file.Length;origin='manual';managed=$false
                loader=$descriptor.loader;version=$descriptor.version;side=$descriptor.side}
            if($layout.protectedPack){$row.origin='pack';$row.packName=$layout.packName}
            $receipt=$managed[$file.Name]
            if($receipt -and (Get-EccModHash $file.FullName) -eq $receipt.Sha256){
                $row.origin='managed';$row.managed=$true
                $row.projectId=$receipt.ProjectId;$row.providerFileId=$receipt.FileId
            }
            $inventory.Add($row)
        }
    }
    $layout.mods=$inventory.ToArray()
    return $layout
}
