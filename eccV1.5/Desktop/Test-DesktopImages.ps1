$ErrorActionPreference='Stop'
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\DesktopImages.ps1"
$modules=Join-Path (Split-Path $PSScriptRoot) Modules
$Root=Join-Path $PSScriptRoot ('ecc-preview-'+[guid]::NewGuid().ToString('N'))
$source=Join-Path $Root client
$dir=Join-Path $source Common\Icons\Items
[void][IO.Directory]::CreateDirectory($dir)
try{
    Add-Type -AssemblyName System.Drawing
    $img=[Drawing.Bitmap]::new(24,24)
    $img.Save((Join-Path $dir Example.png),[Drawing.Imaging.ImageFormat]::Png)
    $img.Save((Join-Path $dir Armor_Chest_Adamantite.png),[Drawing.Imaging.ImageFormat]::Png)
    $img.Dispose()
    $request=@{imageId=[guid]::NewGuid().ToString('N');imageAction='repair';source=$source}
    $profile=@{FolderPath=$source;KnownGame='Hytale'}
    $result=Invoke-DesktopImages Hytale $profile $request
    $result.message
    if($result.images -ne 2){throw 'Repair failed'}
    $armor=@{}
    Add-DesktopThumbnail Hytale Item @{FullType='Armors/Adamantite/Chest'} $armor
    if(!$armor.thumbnail){throw 'Hytale category matching failed'}
    $row=@{}
    Add-DesktopThumbnail Hytale Item @{FullType='Example'} $row
    if(!$row.thumbnail){throw 'Missing thumbnail'}
    $signal=[Threading.EventWaitHandle]::new($false,'ManualReset',('Local\EccImage'+$request.imageId))
    try{
        $request.imageAction='cancel'
        [void](Invoke-DesktopImages Hytale $profile $request)
        $request.imageAction='repair'
        if(!(Invoke-DesktopImages Hytale $profile $request).cancelled){throw 'Cancel failed'}
    }finally{$signal.Dispose()}
    if(@(Get-ChildItem -LiteralPath "$Root\Config\AssetCache\_ImageBuild" -Force).Count){throw 'Orphan stage'}
    $config=Join-Path $Root Config
    $next=Join-Path $Root moved
    [void][IO.Directory]::CreateDirectory($next)
    Move-Item -LiteralPath $config -Destination $next
    $RootBefore=$Root
    try{
        $Root=$next
        $script:desktopImages.maps=@{}
        $again=@{}
        Add-DesktopThumbnail Hytale Item @{FullType='Example'} $again
        if($again.thumbnail -ne $row.thumbnail){throw 'Relocated preview missing'}
        $absent=@{}
        Add-DesktopThumbnail Hytale Item @{FullType='Missing'} $absent
        if($absent.thumbnail){throw 'Incorrect fallback'}
    }finally{$Root=$RootBefore}
    $profile.KnownGame='ProjectZomboid'
    $textures=Join-Path $source media\textures
    [void][IO.Directory]::CreateDirectory("$textures\vehicles")
    Copy-Item -LiteralPath "$dir\Example.png" -Destination "$textures\Item_Hammer.png"
    Copy-Item -LiteralPath "$dir\Example.png" -Destination "$textures\vehicles\Truck.png"
    $pz=Invoke-DesktopImages ProjectZomboid $profile $request
    if($pz.images -ne 2){throw 'PZ repair failed'}
    $script:desktopImages.maps=@{}
    $item=@{};$vehicle=@{}
    Add-DesktopThumbnail ProjectZomboid Item @{FullType='Base.Hammer';IconName='Hammer'} $item
    Add-DesktopThumbnail ProjectZomboid Vehicle @{FullType='Base.Truck';VehicleName='Truck'} $vehicle
    if(!$item.thumbnail -or !$vehicle.thumbnail){throw 'PZ preview missing'}
    $import=Join-Path $Root Config\AssetCache\ProjectZomboid\ImportedClient
    [void][IO.Directory]::CreateDirectory("$import\Art")
    [void][IO.Directory]::CreateDirectory("$import\Metadata")
    [IO.File]::WriteAllText("$import\import-manifest.json",'{"itemFolder":"D:/previous/Config/AssetCache/ProjectZomboid/ImportedClient/Art"}')
    [IO.File]::WriteAllText("$import\Metadata\items.xml",'<itemManager><m_Items><m_Texture>DifferentTexture</m_Texture><m_Model>Item_MyModel</m_Model></m_Items></itemManager>')
    $img=[Drawing.Bitmap]::new(24,24)
    $img.Save("$import\Art\DifferentTexture.jpg",[Drawing.Imaging.ImageFormat]::Jpeg)
    $img.Dispose()
    $script:desktopImages.maps=@{}
    $importRow=@{}
    Add-DesktopThumbnail ProjectZomboid Item @{FullType='Base.Imported';ItemName='MyModel'} $importRow
    if(!$importRow.thumbnail){throw 'Imported XML/JPEG mapping failed'}
    $profile.Prefix='pztest'
    $scripts=Join-Path $source media\scripts
    foreach($kind in 'Item','Vehicle'){
        [void][IO.Directory]::CreateDirectory("$scripts\$($kind)s")
        $file="$scripts\$($kind)s\added.txt"
        [IO.File]::WriteAllText($file,("module Base"+[Environment]::NewLine+"{"+[Environment]::NewLine+"$kind Added"+[Environment]::NewLine+"{"+[Environment]::NewLine+"}"+[Environment]::NewLine+"}"))
        $note=''
        $entries=@(Get-DesktopPzEntries $profile $kind @() ([ref]$note))
        $note
        if($entries.Count -ne 1 -or $entries[0].FullType -ne 'Base.Added'){throw "Script scan failed for $kind"}
        $entries=@(Get-DesktopPzEntries $profile $kind @() ([ref]$note))
        if($entries.Count -ne 1 -or $note -notmatch 'cache memory'){throw "Script cache failed for $kind"}
        [IO.File]::AppendAllText($file,([Environment]::NewLine+"$kind Unfinished"+[Environment]::NewLine+"{"))
        [IO.File]::SetLastWriteTimeUtc($file,[datetime]::UtcNow.AddMinutes(2))
        $entries=@(Get-DesktopPzEntries $profile $kind @() ([ref]$note))
        if($note -notmatch 'partial'){throw "Missing degraded scan evidence for $kind"}
    }
    [void][IO.Directory]::CreateDirectory("$Root\Profiles")
    $profile.Prefix='pztest'
    $path="$Root\Profiles\fixture.json"
    [IO.File]::WriteAllText($path,($profile|ConvertTo-Json -Compress))
    [void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$PSScriptRoot\Host\bin\Portable\Ecc.ProfileTypes.dll"))
    $payload=@{tab='Items';search='Base.3030Box';prefix='pztest';profileRevision=[Ecc.ConfigFiles]::Read($path,$null).Hash;offset=0}
    Copy-Item -LiteralPath "$dir\Example.png" -Destination "$Root\Config\AssetCache\ProjectZomboid\TexturePackItems\Item_RifleAmmo308.png"
    $reply=($payload|ConvertTo-Json -Compress)|powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PSScriptRoot\CommandCatalog.ps1" -Root $Root
    $catalog=$reply|ConvertFrom-Json
    if(!$catalog.ok -or !$catalog.result.entries[0].thumbnail){throw "Reopen failed: $($catalog.error)"}
    $payload.imageAction='repair'
    $payload.imageId=[guid]::NewGuid().ToString('N')
    $payload.source=$source
    $reply=($payload|ConvertTo-Json -Compress)|powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PSScriptRoot\CommandCatalog.ps1" -Root $Root
    $repair=($reply|Select-Object -Last 1)|ConvertFrom-Json
    if(!$repair.ok -or !$repair.result.images){throw "Worker repair failed: $($repair.error)"}
    # Exercise the archive backend directly to avoid installed-version discovery on the test host.
    $jar="$Root\synthetic.jar"
    $zip=[IO.Compression.ZipFile]::Open($jar,'Create')
    try{
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,"$dir\Example.png",'assets/minecraft/textures/item/pixel.png')
        $json=@{
            'assets/minecraft/models/item/example.json'='{"textures":{"layer0":"#icon","icon":"minecraft:item/pixel"}}'
            'assets/minecraft/lang/en_us.json'='{"item.minecraft.example":"Localized Example"}'
        }
        foreach($entry in $json.Keys){
            $writer=[IO.StreamWriter]::new($zip.CreateEntry($entry).Open())
            try{$writer.Write($json[$entry])}finally{$writer.Dispose()}
        }
    }finally{$zip.Dispose()}
    $mc=Join-Path $Root Config\AssetCache\Minecraft
    $map=@{}
    $builder=Import-Module (Join-Path $modules GameImages.psm1) -PassThru -DisableNameChecking
    & $builder {param($jar,$mc,$map) _ImageZipBuild $jar Minecraft $mc $map @{}} $jar $mc $map
    $spawner=Get-DesktopSpawnerModule
    $names=@(& $spawner {param($jar) _GetMinecraftSpawnerItemsFromJar $jar} $jar)
    if(!$map['minecraft:example'] -or $names[0].DisplayName -ne 'Localized Example' -or !$names[0].DisplayCategory){throw 'Minecraft texture and language resolution failed'}
    [IO.File]::WriteAllText("$mc\desktop-items.json",(ConvertTo-Json -InputObject $names -Compress))
    $merged=@(Get-DesktopMinecraftItems @(@{FullType='minecraft:bundled';DisplayName='Bundled Example'}))
    if($merged.Count -ne 2){throw 'Minecraft bundled fallback lost'}
    # Separate writable profile root, partial local definitions and packaged catalogs.
    [IO.File]::WriteAllText("$Root\Config\CommandCatalog.json",'{"Games":{"Minecraft":{"Commands":[{"Label":"Local fixture","Command":"fixture-local"}]}}}')
    foreach($game in 'Minecraft','Hytale','ProjectZomboid'){
        $profile=@{Prefix='FIX';KnownGame=$game;GameName=$game;FolderPath=$Root;ExtraCommands=@{fixture=@{Command='fixture-extra';Type='SendCommand'}}}
        [IO.File]::WriteAllText($path,($profile|ConvertTo-Json -Depth 5 -Compress))
        $payload=@{tab='Items';prefix='FIX';profileRevision=[Ecc.ConfigFiles]::Read($path,$null).Hash;offset=0;search=''}
        foreach($tab in @('Items','Commands','Vehicles')){
            if($tab -eq 'Vehicles' -and $game -ne 'ProjectZomboid'){continue}
            $payload.tab=$tab
            $payload.search=if($tab -eq 'Items' -and $game -eq 'Hytale'){'Winter Holiday_Props'}else{''}
            $reply=($payload|ConvertTo-Json -Compress)|powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PSScriptRoot\CommandCatalog.ps1" -Root $Root
            $catalog=$reply|ConvertFrom-Json
            if(!$catalog.ok -or !$catalog.result.total){throw "$game $tab missing. $($catalog.error)"}
            $page=$catalog.result.entries
            if($tab -eq 'Commands'){
                if($catalog.result.total -lt 3){throw "$game packaged commands lost"}
                if($game -eq 'Minecraft' -and ($page.command -notcontains 'fixture-local' -or $page.command -notcontains 'fixture-extra')){throw 'Custom commands lost'}
            }else{
                if(!($page|Where-Object thumbnail)){throw "$game $tab artwork missing"}
                if($game -eq 'Hytale' -and $page[0].command -notmatch '"[^"]+Winter Holiday_Props[^"]+"'){throw 'Hytale spaced ID lost'}
            }
            "$game $tab bundled fallback passed"
        }
    }
    'PASS'
}finally{
    if((Resolve-Path -LiteralPath $Root).Path -eq $Root -and (Split-Path $Root -Leaf) -match '^ecc-preview-[0-9a-f]{32}$'){Remove-Item -LiteralPath $Root -Recurse -Force}
}

