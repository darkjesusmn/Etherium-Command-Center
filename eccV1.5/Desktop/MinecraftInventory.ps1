# Local metadata only. No scripts or JARs are executed during discovery.
function Read-MinecraftMarker($Path){
    $file=[IO.File]::OpenRead((LocalPath $Path))
    try{
        [Ecc.ModStageIO]::EnsureRegular($file)
        if($file.Length -gt 2MB){Refuse 'The pack marker is too large. Check the Minecraft server folder.'}
        $reader=[IO.StreamReader]::new($file)
        try{return ($reader.ReadToEnd()|ConvertFrom-Json -ErrorAction Stop)}finally{$reader.Dispose()}
    }finally{$file.Dispose()}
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
function Get-MinecraftLayout($Folder){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        Add-Type -AssemblyName System.IO.Compression
        $loaders=@{};$versions=@{};$vanilla=$false
        $result=@{loader='Unknown';version='';packName='';protectedPack=$false}
        foreach($marker in 'manifest.json','minecraftinstance.json','modrinth.index.json','pack.toml','server-setup-config.yaml'){
            $path=LocalPath "$Folder\$marker"
            if(![IO.File]::Exists($path)){continue}
            $result.protectedPack=$true
            if(!$result.packName){$result.packName=$marker}
            if($marker -notmatch '\.json$'){continue}
            try{$data=Read-MinecraftMarker $path}catch{continue}
            if($data.name -is [string] -and $data.name -match '^[^\x00-\x1f]{1,128}$'){$result.packName=$data.name}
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
                if(![IO.File]::Exists((LocalPath "$($sub.FullName)\win_args.txt"))){continue}
                $loaders[$loader]=$true
                if($sub.Name -match '^(1\.\d+(?:\.\d+)?)-'){$versions[$Matches[1]]=$true}
                elseif($loader -eq 'NeoForge' -and $sub.Name -match '^(2[01])\.(\d+)\.'){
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
        if($loaders.Count -gt 1 -or $versions.Count -gt 1){$result.loader='Mixed'}
        elseif($loaders.Count){$result.loader=@($loaders.Keys)[0]}
        elseif($vanilla){$result.loader='Vanilla'}
        if($versions.Count -eq 1){$result.version=@($versions.Keys)[0]}
        $failed=$false
        return $result
    }finally{if($script:eccWork){Complete-EccSpan 'Get-MinecraftLayout' $timer $failed}}
}
function Assert-MinecraftLayout($Context){
    if($Context.Game -ne 'Minecraft' -or $Context.Packs){return}
    $layout=Get-MinecraftLayout $Context.Folder
    if($layout.protectedPack){Refuse 'Existing pack detected. Use an independent server folder to preserve the current pack.'}
    if($layout.loader -eq 'Vanilla'){Refuse 'Vanilla cannot load mods. Configure a supported server loader before installing JARs.'}
    if($layout.loader -eq 'Mixed'){Refuse 'Conflicting Minecraft loaders or versions. Verify this installation before adding mods.'}
    if($layout.loader -ne 'Unknown' -and $layout.loader -ne $Context.Loader){Refuse 'Selected loader does not match the Minecraft server.'}
    if($layout.version -and $layout.version -ne $Context.Version){Refuse 'Selected game version does not match the Minecraft server.'}
}
function Get-MinecraftInventory($Folder,$Policy){
    $layout=Get-MinecraftLayout $Folder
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
