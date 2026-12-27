# Offline CurseForge contract and real disposable Windows worker round trips.
$ErrorActionPreference='Stop'
foreach($file in 'WorkerTiming','LocalGuards','ModStaging','ModTransaction','ModProvider','Test-Phase9Worker'){. "$PSScriptRoot\$file.ps1"}
Add-Type -AssemblyName System.IO.Compression
$fixture=LocalPath "$PSScriptRoot\Host\obj\games10-$([guid]::NewGuid().ToString('N'))"
function Set-TestGame($game,$prefix){
    $script:folder="$fixture\Games\$prefix"
    $null=[IO.Directory]::CreateDirectory("$folder\mods")
    $script:definition=@{Prefix=$prefix;KnownGame=$game;GameName=$game;FolderPath=$folder;ProcessName='java';ExePath='server.jar'}
    $script:profilePath="$fixture\Profiles\$prefix.json"
    [IO.File]::WriteAllText($profilePath,($definition|ConvertTo-Json))
    $script:revision=Get-EccModHash $profilePath
    $script:policy=@{EccRoot=$fixture;Prefix=$prefix;Revision=$revision;CanApply={$true}
        Api=@{GameId=70216;ClassId=9137}
        ApiFixture={
            param($route)
            $script:routes.Add($route)
            if($route -like 'mods/search?*'){return @{data=@($script:project);pagination=@{totalCount=1}}}
            if($route -match '^mods/1/files\?'){return @{data=@($script:release)}}
            if($route -eq 'mods/1'){return @{data=$script:project}}
            if($route -eq 'mods/1/files/2'){return @{data=$script:release}}
            throw 'Unexpected API call'
        }
        DownloadFixture={return [IO.MemoryStream]::new($script:blob)}
    }
    $script:routes=[Collections.Generic.List[string]]::new()
    $script:project=@{id=1;name='Demo';summary='Demonstration';authors=@(@{name='Author'});categories=@(@{id=42;name='Gameplay'})
        logo=@{thumbnailUrl='https://media.forgecdn.net/avatars/thumbnails/1/2/256/256/demo.png'};links=@{};allowModDistribution=$true}
    $script:release=@{id=2;modId=1;fileName='demo.jar';displayName='Demo';isAvailable=$true;releaseType=1;fileDate='2026-01-01'
        downloadUrl='https://edge.forgecdn.net/files/1/2/demo.jar';gameVersions=@('1.0','Server')}
    $project.latestFiles=@($release)
    if($game -eq 'Hytale'){
        $project.classId=9137;$project.gameId=$release.gameId=70216
        $project.links.websiteUrl='https://www.curseforge.com/hytale/mods/demo'
    }else{
        $project.classId=6;$project.gameId=$release.gameId=432
        $project.links.websiteUrl='https://www.curseforge.com/minecraft/mc-mods/demo'
    }
}
function New-TestJar($entries){
    $memory=[IO.MemoryStream]::new()
    $jar=[IO.Compression.ZipArchive]::new($memory,'Create',$true)
    foreach($path in $entries.Keys){
        $writer=[IO.StreamWriter]::new($jar.CreateEntry($path).Open())
        $writer.Write($entries[$path]);$writer.Dispose()
    }
    $jar.Dispose()
    $script:blob=$memory.ToArray()
    $memory.Dispose()
    $release.fileLength=$blob.Length
    $hash=[Security.Cryptography.SHA1]::Create()
    try{$release.hashes=@(@{algo=1;value=[BitConverter]::ToString($hash.ComputeHash($blob)).Replace('-','')})}finally{$hash.Dispose()}
}
function Read-GameTool($values=@{operation='Inspect'},[switch]$ExpectNoKey){
    $data=@{prefix=$definition.Prefix;profileRevision=$revision}+$values
    $reply=(Invoke-GameFixtureWorker $data $fixture | Select-Object -Last 1)|ConvertFrom-Json
    if($ExpectNoKey){if($reply.ok -or $reply.error -notmatch 'API key'){throw 'Wrong missing-key handling'};return}
    if(!$reply.ok){throw "Worker error $($reply.error)"}
    return $reply.result
}
function Invoke-Catalog($params){
    Invoke-EccModProvider $params $policy $definition.GameName $folder $definition
}
function Test-Catalog($version,$loader,$expectedRoute){
    $filter=@{gameVersion=$version;loader=$loader}
    Read-GameTool @{operation='Mod';op='Search'} -ExpectNoKey
    $missing=Read-GameTool @{operation='Mod';op='Search';automatic=$true}
    if(!$missing.needsKey -or $missing.items.Count){throw 'Unconfigured automatic search should offer setup.'}
    $search=Invoke-Catalog ($filter+@{op='Search';categoryId=42})
    $row=$search.items[0]
    if($routes[0] -notmatch $expectedRoute -or $routes[0] -notmatch 'categoryId=42' -or $row.author -ne 'Author' -or
       !$row.thumbnail -or !$row.source -or $row.side -ne 'Server' -or $search.categories[0].name -ne 'Gameplay'){throw "Metadata mismatch $($routes[0])"}
    $project.logo.thumbnailUrl='https://media.forgecdn.net/avatars/../other.jpg'
    $project.links.websiteUrl='https://example.invalid/demo'
    $unsafe=(Invoke-Catalog @{op='Search'}).items[0]
    if($unsafe.source -or $unsafe.thumbnail){throw 'Unexpected provider URL accepted.'}
    $release.dependencies=@(@{modId=44;relationType=3},@{modId=45;relationType=2},@{modId=46;relationType=5})
    $versions=Invoke-Catalog ($filter+@{op='Versions';projectId=1})
    $release.dependencies=@()
    $v=$versions.versions[0]
    if($versions.versions.Count -ne 1 -or !$v.available -or $v.required[0] -ne 'Project 44' -or $v.optional[0] -ne 'Project 45' -or $v.conflicts[0] -ne 'Project 46'){throw 'Missing release details'}
    $release.gameVersions[-1]='Client'
    if((Invoke-Catalog ($filter+@{op='Versions';projectId=1})).versions[0].available){throw 'Client-only release offered'}
    $release.gameVersions[-1]='Server'
}
try{
    $null=[IO.Directory]::CreateDirectory("$fixture\Profiles")
    Set-TestGame Hytale HY
    # Exercise the same reader for picked and downloaded JARs without executing a loader.
    $probe="$fixture\probe.jar"
    foreach($case in @(
        @('Hytale','manifest.json','{"Group":"Sample","Name":"Demo","Version":"1.0"}'),
        @('Fabric','fabric.mod.json','{"id":"fixture","version":"1"}'),
        @('Quilt','quilt.mod.json','{"quilt_loader":{"id":"fixture","version":"1"}}'),
        @('Forge','META-INF/mods.toml','modLoader="javafml"'),
        @('NeoForge','META-INF/neoforge.mods.toml','modLoader="javafml"')
    )){
        $descriptors=@{}
        $descriptors[$case[1]]=$case[2]
        New-TestJar $descriptors
        [IO.File]::WriteAllBytes($probe,$blob)
        Assert-ModJar $probe @{Loader=$case[0]}
        # Keep the descriptor bytes intact and change only its recorded ZIP CRC.
        $central=[BitConverter]::ToUInt32($blob,$blob.Length-6)
        $blob[$central+16]=$blob[$central+16] -bxor 1
        [IO.File]::WriteAllBytes($probe,$blob)
        try{Assert-ModJar $probe @{Loader=$case[0]};throw 'Accepted invalid descriptor CRC'}
        catch{if($_.Exception.Message -notmatch 'checksum|CRC'){throw}}
    }
    # A class-heavy JAR is inspected in place. The same size ZIP must still
    # be rejected by the stricter extraction policy.
    $zip=[IO.Compression.ZipArchive]::new([IO.File]::Create($probe),'Create')
    try{
        $writer=[IO.StreamWriter]::new($zip.CreateEntry('fabric.mod.json').Open())
        try{$writer.Write('{"id":"large","version":"1.0"}')}finally{$writer.Dispose()}
        for($i=0;$i -lt 10000;$i++){$null=$zip.CreateEntry("classes/$i.class")}
    }finally{$zip.Dispose()}
    Assert-ModJar $probe @{Loader='Fabric'}
    if((Read-MinecraftJar $probe).version -ne '1.0'){throw 'Inventory failed to read large JAR'}
    $reader=[IO.File]::OpenRead($probe)
    try{
        try{$null=[Ecc.ModStageIO]::DirectoryCrcs($reader);throw 'ZIP extraction limit changed'}
        catch{if($_.Exception.Message -notmatch 'unsupported mod ZIP'){throw}}
    }finally{$reader.Dispose()}
    'PASS five descriptor formats and CRC refusals, large JAR inventory, unchanged extraction limit.'
    New-TestJar @{'manifest.json'='{"Group":"Sample","Name":"Demo","Version":"1.0"}'}
    Test-Catalog '1.0' 'Hytale' 'gameId=70216&classId=9137&.*gameVersion=1.0'
    $request=@{op='Plan';gameVersion='1.0';targets=@(@{projectId='1';fileId='2'})}
    $preview=(Invoke-Catalog $request).plan
    if(!$preview.ok){throw $preview.issues[0]}
    $submit=$request.Clone();$submit.op='Apply';$submit.token=$preview.token
    $receipt=Invoke-Catalog $submit
    $read=Read-GameTool
    if(!$read.files[0].enabled -or $read.files[0].name -ne 'demo.jar'){throw 'Hytale install missing'}
    $null=Read-GameTool @{operation='Hytale';op='Notes';fileId=$read.files[0].fileId;notes='Keep these notes'}
    $null=Read-GameTool @{operation='Hytale';op='Toggle';fileId=$read.files[0].fileId}
    $off=Read-GameTool
    if($off.files[0].enabled -or $off.files[0].notes -ne 'Keep these notes' -or !(Test-Path "$folder\mods_disabled\demo.jar")){throw 'Hytale disabled mod or notes lost'}
    if((Invoke-Catalog $request).plan.ok){throw 'Disabled Hytale JAR allowed a duplicate'}
    $null=Read-GameTool @{operation='Hytale';op='Toggle';fileId=$off.files[0].fileId}
    if(!(Read-GameTool).files[0].enabled -or (Get-EccModHash $profilePath) -ne $revision){throw 'Hytale profile changed'}
    $null=Read-GameTool @{operation='Mod';op='Restore';transactionId=$receipt.transactionId}
    if((Read-GameTool).files.Count){throw 'Hytale rollback incomplete'}
    'PASS Hytale catalog fixture, key refusal, release filtering, verified install, worker restart, notes, toggle, restore and profile preservation.'

    Set-TestGame Minecraft PACK
    $folder="$folder\SERVER-PACK-Society-Sunlit-Valley-4.1.5A"
    $definition.FolderPath=$folder
    [IO.File]::WriteAllText($profilePath,($definition|ConvertTo-Json))
    $revision=$policy.Revision=Get-EccModHash $profilePath
    $null=[IO.Directory]::CreateDirectory("$folder\mods")
    $null=[IO.Directory]::CreateDirectory("$folder\libraries\net\minecraftforge\forge\1.20.1-47.4.0")
    [IO.File]::WriteAllLines("$folder\variables.txt",@('MINECRAFT_VERSION=1.20.1','MODLOADER=Forge','MODLOADER_VERSION=47.4.0','PRIVATE_VALUE=ignore-this'))
    foreach($name in 'run.bat','start.bat'){[IO.File]::WriteAllText("$folder\$name",'exit /b 99')}
    foreach($n in 1..312){
        New-TestJar @{'META-INF/mods.toml'=("modLoader=`"javafml`"`n[[mods]]`nmodId=`"fixture$n`"`nversion=`"2.0.$n`"")
            'META-INF/MANIFEST.MF'="Manifest-Version: 1.0`r`nImplementation-Version: 2.0.$n`r`n"}
        [IO.File]::WriteAllBytes("$folder\mods\fixture-$n-forge-1.20.1-2.0.$n.jar",$blob)
    }
    $snapshot=Read-GameTool
    $mc=$snapshot.minecraft
    if(!$mc.protectedPack -or $mc.packName -ne 'Society Sunlit Valley' -or $mc.packVersion -cne '4.1.5A' -or
        $mc.packVersionSource -ne 'folder' -or $mc.version -ne '1.20.1' -or $mc.loader -ne 'Forge' -or $mc.loaderVersion -ne '47.4.0' -or
        $mc.packNameSource -ne 'folder' -or $mc.packProjectId -or $mc.packFileId -or $mc.mods.Count -ne 312 -or
        @($mc.mods|Where-Object {$_.origin -ne 'pack' -or $_.loader -ne 'Forge' -or $_.managed}).Count -or ($snapshot|ConvertTo-Json -Depth 8) -match 'ignore-this'){
        throw 'Server pack metadata or manual inventory protection failed'
    }
    $unsafe=Invoke-Catalog @{op='Plan';gameVersion='1.20.1';loader='Forge';targets=@(@{projectId='1';fileId='2'})}
    if($unsafe.plan.ok -or $unsafe.plan.issues[0] -notmatch 'Existing pack' -or $routes.Count){throw 'Manual pack permitted JAR planning'}
    $project.classId=4471
    $release.isServerPack=$true
    $release.fileName='SERVER-PACK-Society-Sunlit-Valley-4.1.5A.zip'
    $lookup=@{op='Versions';packs=$true;projectId=1}
    if((Invoke-Catalog $lookup).versions[0].description -notmatch 'Same version label'){throw 'Matching pack release not identified'}
    $release.fileName='SERVER-PACK-Society-Sunlit-Valley-4.1.6.zip'
    if((Invoke-Catalog $lookup).versions[0].description -notmatch 'Different version label'){throw 'Different pack release not identified'}
    [IO.File]::WriteAllText("$folder\manifest.json",'{"name":"Publisher name","version":"5.0","minecraft":{"version":"1.20.1"}}')
    [IO.File]::WriteAllText("$folder\minecraftinstance.json",'{"name":"Local rename","installedModpack":{"addonID":123,"fileID":"456","version":"4.9"}}')
    [IO.File]::WriteAllText("$folder\modrinth.index.json",'{"name":"Alternate","versionId":"3.0"}')
    $official=Get-MinecraftLayout $folder
    if(!$official.packConflict -or (Invoke-Catalog $lookup).comparison -notmatch 'disagree'){throw 'Conflicting instance metadata must require manual comparison'}
    if($official.packVersion -ne '5.0' -or $official.packName -ne 'Publisher name' -or $official.packNameSource -ne 'manifest.json' -or
        $official.packVersionSource -ne 'manifest.json' -or $official.packProjectId -cne '123' -or $official.packFileId -cne '456'){throw 'Manifest precedence or local instance ID pair lost'}
    foreach($bad in 'null','0','-1','2147483648','"001"','[123]','"123x"'){
        [IO.File]::WriteAllText("$folder\minecraftinstance.json",('{"fileID":999,"installedModpack":{"addonID":123,"fileID":'+$bad+'}}'))
        $invalid=Get-MinecraftLayout $folder
        if($invalid.packProjectId -or $invalid.packFileId){throw 'Invalid or incomplete instance ID pair accepted'}
    }
    foreach($suffix in '1.20.1','47.4.0','Forge-47.4.1','MC-1.21.1'){
        $misleading="$fixture\Games\SERVER-PACK-Example-$suffix"
        $null=[IO.Directory]::CreateDirectory($misleading)
        [IO.File]::Copy("$folder\variables.txt","$misleading\variables.txt")
        [IO.File]::WriteAllText("$misleading\manifest.json",'{broken')
        $hint=Get-MinecraftLayout $misleading
        if(!$hint.protectedPack -or $hint.packName -ne 'Example' -or $hint.packVersion -or $hint.packVersionSource){throw "Misleading pack version $suffix"}
    }
    if(!$script:eccWork.'Read-MinecraftMarker'.errors){throw 'Missing malformed marker diagnostics'}
    'PASS Minecraft protected 312-JAR pack, game/loader exclusions, offline comparisons, manifest precedence and validated local ID pairs.'

    Set-TestGame Minecraft MC
    $release.gameVersions=@('1.21.1','Fabric','Server')
    $request.gameVersion='1.21.1';$request.loader='Fabric'
    Test-Catalog '1.21.1' 'Fabric' 'gameId=432&classId=6&.*gameVersion=1.21.1&modLoaderType=4'
    $rootJar="$folder\server.jar"
    $manifest='META-INF/MANIFEST.MF'
    New-TestJar @{$manifest='Main-Class: net.minecraft.bundler.Main';'version.json'='{"id":"1.21.1"}'}
    [IO.File]::WriteAllBytes($rootJar,$blob)
    $vanilla=Read-GameTool
    if($vanilla.minecraft.loader -ne 'Vanilla' -or $vanilla.minecraft.version -ne '1.21.1' -or (Invoke-Catalog $request).plan.ok){throw 'Vanilla server detection failed'}
    foreach($test in @(@('forge','net\minecraftforge\forge\1.21.1-52.0.0'),@('neoforge','net\neoforged\neoforge\21.1.20'))){
        $path="$folder\libraries\$($test[1])\win_args.txt"
        $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
        [IO.File]::WriteAllText($path,'fixture')
        if((Get-MinecraftLayout $folder).loader -ne $test[0] -or (Invoke-Catalog $request).plan.ok){throw 'Forge loader detection or mismatch refusal failed'}
        [IO.File]::Delete($path)
    }
    $quilt="$folder\quilt-server-launch.jar"
    New-TestJar @{$manifest='Main-Class: org.quiltmc.loader.impl.launch.server.QuiltServerLauncher'}
    [IO.File]::WriteAllBytes($quilt,$blob)
    if((Get-MinecraftLayout $folder).loader -ne 'Quilt'){throw 'Quilt detection failed'}
    New-TestJar @{$manifest='Main-Class: net.fabricmc.loader.impl.launch.server.FabricServerLauncher'}
    [IO.File]::WriteAllBytes("$folder\fabric-server-launch.jar",$blob)
    if((Get-MinecraftLayout $folder).loader -ne 'Mixed' -or (Invoke-Catalog $request).plan.ok){throw 'Mixed loader check failed'}
    [IO.File]::Delete($quilt)
    $request.gameVersion='1.20.1'
    if((Invoke-Catalog $request).plan.ok){throw 'Version mismatch accepted'}
    $request.gameVersion='1.21.1'
    New-TestJar @{'fabric.mod.json'='{"version":"1.2.3","environment":"client"}'}
    $preview=(Invoke-Catalog $request).plan
    if(!$preview.ok){throw $preview.issues[0]}
    $submit=$request.Clone();$submit.op='Apply';$submit.token=$preview.token
    try{$null=Invoke-Catalog $submit;throw 'Allowed client-only JAR'}catch{if($_.Exception.Message -notmatch 'declares a client-only'){throw}}
    foreach($invalid in '{}','[{}]','{"id":"no_version"}','{"invalid":'){
        New-TestJar @{'fabric.mod.json'=$invalid}
        $submit.token=(Invoke-Catalog $request).plan.token
        try{$null=Invoke-Catalog $submit;throw 'Accepted malformed loader metadata'}catch{if($_.Exception.Message -notmatch 'loader manifest'){throw}}
    }
    if(!$script:eccWork.'Assert-ModJar'.errors -or (Test-Path "$folder\mods\demo.jar")){throw 'Missing descriptor rejection or diagnostics'}
    New-TestJar @{'fabric.mod.json'='{"id":"demo","version":"1.2.3","environment":"server"}'}
    [IO.File]::WriteAllBytes("$folder\mods\existing.jar.disabled",$blob)
    [IO.File]::WriteAllText("$folder\server.properties",'max-players=12')
    $null=[IO.Directory]::CreateDirectory("$folder\world\playerdata")
    [IO.File]::WriteAllText("$folder\world\playerdata\fixture.dat",'unchanged')
    $submit.token=(Invoke-Catalog $request).plan.token
    $source="$fixture\manual"
    $null=[IO.Directory]::CreateDirectory($source)
    [IO.File]::WriteAllText("$source\manifest.json",'{"name":"Protected copy","minecraft":{"version":"1.21.1"}}')
    [IO.File]::Copy("$source\manifest.json","$folder\manifest.json")
    $pack=Read-GameTool
    if(!$pack.minecraft.protectedPack -or $pack.minecraft.packName -ne 'Protected copy' -or $pack.files[0].origin -ne 'pack'){throw 'Manual pack missing'}
    try{$null=Invoke-Catalog $submit;throw 'Allowed manual pack modification'}catch{if($_.Exception.Message -notmatch 'Existing pack'){throw}}
    if((Get-EccModHash "$source\manifest.json") -ne (Get-EccModHash "$folder\manifest.json")){throw 'Pack changed'}
    [IO.File]::Delete("$folder\manifest.json")
    $receipt=Invoke-Catalog $submit
    $mc=Read-GameTool
    $active=@($mc.files|Where-Object enabled)
    if($mc.minecraft.loader -ne 'Fabric' -or $mc.files.Count -ne 2 -or $active.Count -ne 1 -or !$active[0].managed -or
       $active[0].projectId -ne 1 -or $active[0].providerFileId -ne 2 -or $active[0].version -ne '1.2.3' -or $active[0].side -ne 'Server'){
        throw 'Minecraft receipt, loader or manifest metadata lost'
    }
    [IO.File]::AppendAllText("$folder\mods\demo.jar",'changed')
    if((Read-GameTool).files.managed -contains $true){throw 'Modified JAR attributed to managed project'}
    [IO.File]::WriteAllBytes("$folder\mods\demo.jar",$blob)
    $manage=@{operation='Mod';op='Manage';action='Disable';projectId='1';fileId='2'}
    $disabled=Read-GameTool $manage
    $off=(Read-GameTool).files|Where-Object managed
    if(!$disabled.transactionId -or !$off.managed -or $off.enabled -or $off.name -ne 'demo.jar.disabled'){throw 'Managed disable failed'}
    if((Invoke-Catalog $request).plan.ok){throw 'Disabled JAR accepted for update'}
    $manage.action='Enable'
    $enabled=Read-GameTool $manage
    if(!((Read-GameTool).files|Where-Object managed).enabled){throw 'Managed enable failed'}
    $manage.action='Uninstall'
    $removed=Read-GameTool $manage
    if((Read-GameTool).files.Count -ne 1 -or !(Invoke-Catalog $request).plan.ok){throw 'Managed uninstall left stale records'}
    foreach($change in $removed,$enabled,$disabled){
        $null=Read-GameTool @{operation='Mod';op='Restore';transactionId=$change.transactionId}
    }
    $null=Read-GameTool @{operation='Mod';op='Restore';transactionId=$receipt.transactionId}
    if((Read-GameTool).files.Count -ne 1 -or [IO.File]::ReadAllText("$folder\server.properties") -ne 'max-players=12' -or
       [IO.File]::ReadAllText("$folder\world\playerdata\fixture.dat") -ne 'unchanged' -or (Get-EccModHash $profilePath) -ne $revision){throw 'Minecraft restore or preservation failed'}
    'PASS Minecraft isolated loader markers, mixed, vanilla, copied pack, filtered release, client rejection, receipt identity, changed JAR, restart, restore, world and profile preservation.'
}finally{
    if([IO.Directory]::Exists($fixture) -and [IO.Path]::GetDirectoryName($fixture) -eq (Resolve-Path "$PSScriptRoot\Host\obj").Path -and [IO.Path]::GetFileName($fixture) -match '^games10-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $fixture -Recurse -Force
    }
}
