# One isolated catalog worker per request. The renderer never supplies an image path.
$script:desktopImages=@{maps=@{}}
function Get-DesktopSpawnerModule {
    if(!$script:desktopImages.catalog){
        $script:desktopImages.catalog=Import-Module (Join-Path $modules SpawnerCatalogs.psm1) -PassThru -DisableNameChecking
    }
    return $script:desktopImages.catalog
}

function ConvertTo-DesktopImageSource([string]$source){
    $base=(LocalPath $Root).TrimEnd('\')+'\'
    $source=LocalPath $source
    if($source.StartsWith($base,[StringComparison]::OrdinalIgnoreCase)){
        return '.\'+$source.Substring($base.Length)
    }
    return $source
}

function Resolve-DesktopImageSource([string]$source){
    # Existing absolute selections and external client folders stay unchanged.
    if(!$source.StartsWith('.\')){return LocalPath $source}
    $base=(LocalPath $Root).TrimEnd('\')+'\'
    $leaf=$source.Substring(2)
    if([IO.Path]::IsPathRooted($leaf) -or $leaf -match '(^|[\\/])\.\.([\\/]|$)'){
        Refuse 'Invalid portable image source.'
    }
    return LocalPath ([IO.Path]::Combine($base,$leaf))
}

function Get-DesktopPzEntries($profile,$kind,$bundled,[ref]$note){
    try{
        $base=LocalPath (Join-Path $Root 'Config\AssetCache\ProjectZomboid')
        [void](LocalPath (Join-Path $base Catalogs))
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables($profile.FolderPath))
        $locations=@($folder)
        $selected=LocalPath (Join-Path $base ("desktop-"+$profile.Prefix+".txt"))
        if([IO.File]::Exists($selected) -and ([IO.FileInfo]$selected).Length -le 8192){
            $locations=@((Resolve-DesktopImageSource ([IO.File]::ReadAllText($selected))),$folder)
        }
        foreach($location in ($locations|Select-Object -Unique)){
            $relative=$kind.ToLowerInvariant()+'s'
            $generated=LocalPath (Join-Path $location "media\scripts\generated\$relative")
            $legacy=LocalPath (Join-Path $location "media\scripts\$relative")
            if(![IO.Directory]::Exists($generated) -and ![IO.Directory]::Exists($legacy)){continue}
            $catalog=Get-DesktopSpawnerModule
            $scan=& $catalog {
                param($base,$location,$kind)
                $script:DesktopPzCache=$base
                $script:ModuleRoot=Join-Path (Split-Path (Split-Path (Split-Path $base))) Modules
                $p=@{FolderPath=$location}
                $rows=if($kind -eq 'Vehicle'){_GetProjectZomboidVehicleCatalog $p}else{_GetProjectZomboidItemCatalog $p}
                @{entries=@($rows);receipt=(_GetProjectZomboidCatalogScanCompleteness $kind)}
            } $base $location $kind
            $evidence=$scan.receipt
            $note.Value="Local $kind scripts — $($evidence.ScanOutcome), cache $($evidence.CatalogCache). Found $($scan.entries.Count). Unreadable files: $([int]$evidence.FilesUnreadable). Unfinished definitions: $([int]$evidence.DefinitionsUnfinished)."
            if(!$scan.entries.Count){continue}
            $merged=@{}
            foreach($entry in $bundled){$merged[$entry.FullType]=$entry}
            foreach($entry in $scan.entries){$merged[$entry.FullType]=$entry}
            return $merged.Values|Sort-Object DisplayName
        }
    }catch{$note.Value='Local script scan unavailable. Showing bundled entries.'}
    return $bundled
}

function Get-DesktopImportedMap($base){
    $folder=LocalPath (Join-Path $base ImportedClient)
    if(![IO.Directory]::Exists($folder)){return}
    $manifest=LocalPath (Join-Path $folder 'import-manifest.json')
    $paths=@{itemFolder='Items';metadataFolder='Metadata'}
    if([IO.File]::Exists($manifest) -and ([IO.FileInfo]$manifest).Length -le 1MB){
        $raw=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($manifest))
        foreach($name in 'itemFolder','metadataFolder'){
            if($raw.$name -match '(?i)(?:^|[\\/])ImportedClient[\\/](.+)$'){$paths[$name]=$Matches[1]}
        }
    }
    foreach($name in 'itemFolder','metadataFolder'){
        $paths[$name]=LocalPath (Join-Path $folder $paths[$name])
        if(!$paths[$name].StartsWith($folder+'\',[StringComparison]::OrdinalIgnoreCase)){return}
    }
    [void](LocalPath (Join-Path $paths.metadataFolder items.xml))
    $catalog=Get-DesktopSpawnerModule
    $imported=& $catalog {param($paths) _PZSharedLoadImportedItemTextureMap -LocalImport ([pscustomobject]$paths)} $paths
    return $imported.ItemTextureByName
}

function Find-DesktopHytaleIcon($index,$segments){
    # Narrow candidates using inverted tokens before applying classic category and material scoring.
    if(!$index.tokens){
        $index.tokens=@{}
        foreach($name in $index.map.PSObject.Properties.Name){
            foreach($token in $name.Split('_')){
                if(!$index.tokens[$token]){$index.tokens[$token]=[Collections.Generic.List[string]]::new()}
                $index.tokens[$token].Add($name)
            }
        }
    }
    $candidates=@{}
    foreach($part in $segments[1..($segments.Count-1)]){
        foreach($token in $part.Split('_')){
            foreach($name in $index.tokens[$token]){$candidates[$name]=1+[int]$candidates[$name]}
        }
    }
    if(!$candidates.Count){return}
    $catalog=Get-DesktopSpawnerModule
    $best=& $catalog {
        param($segments,$candidates)
        $score=19;$best=''
        foreach($name in $candidates.Keys){
            if($segments.Count -gt 2 -and $candidates[$name] -lt 2){continue}
            $value=_GetHytaleSpawnerIconTokenScore $segments $segments[0] $name.Split('_') $name
            if($value -gt $score){$score=$value;$best=$name}
            elseif($value -eq $score){$best=''}
        }
        return $best
    } $segments $candidates
    if($best){return $index.map.$best}
}
function Invoke-DesktopImages($game,$profile,$request){
    $imageClock=[Diagnostics.Stopwatch]::StartNew()
    $imageFailed=$false
    try{Invoke-DesktopImageAction $game $profile $request}
    catch{$imageFailed=$_;throw}
    finally{if($script:eccWork){Complete-EccSpan 'Invoke-DesktopImages' $imageClock $imageFailed}}
}
function Invoke-DesktopImageAction($game,$profile,$request){
    if($game -notin 'Minecraft','Hytale','ProjectZomboid'){Refuse 'No image utility for this game.'}
    $profile.KnownGame=$game
    $action=$request.imageAction
    if($action -notin 'detect','repair','cancel' -or $request.imageId -cnotmatch '^[0-9a-f]{32}$'){Refuse 'Invalid image request.'}
    $eventName='Local\EccImage'+$request.imageId
    if($action -eq 'cancel'){
        try{$signal=[Threading.EventWaitHandle]::OpenExisting($eventName)}
        catch{Refuse 'The build has already ended or is still queued. Check progress and retry.'}
        try{[void]$signal.Set();return @{message='Cancellation requested. Waiting for cleanup.'}}finally{$signal.Dispose()}
    }
    $signal=[Threading.EventWaitHandle]::new($false,'ManualReset',$eventName)
    $lease=$null
    try{
        $profile.FolderPath=LocalPath ([Environment]::ExpandEnvironmentVariables($profile.FolderPath))
        if($game -eq 'Hytale' -and $profile.AssetFile){
            $profile.AssetFile=LocalPath ([IO.Path]::Combine($profile.FolderPath,[Environment]::ExpandEnvironmentVariables($profile.AssetFile)))
        }
        $builder=Import-Module (Join-Path $modules GameImages.psm1) -PassThru -DisableNameChecking
        if($action -eq 'repair'){
            $source=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$request.source))
            if($source.Length -le 3 -or $source.Contains('%') -or ![IO.Directory]::Exists($source)){Refuse 'Choose an existing local client folder.'}
            $cache=LocalPath (Join-Path $Root 'Config\AssetCache')
            [Ecc.Diagnostics]::AssertPortableWrite($Root,$cache)
            [void][IO.Directory]::CreateDirectory($cache)
            foreach($sub in '_ImageBuild',$game,"$game\Items","$game\VehiclePreviews","$game\TexturePackItems"){
                [void](LocalPath (Join-Path $cache $sub))
            }
            try{
                $lockPath=LocalPath (Join-Path $cache '.desktop-images.lock')
                [Ecc.Diagnostics]::AssertPortableWrite($Root,$lockPath)
                # Older workers left an empty lock. Never delete a shared file or user data.
                if([IO.File]::Exists($lockPath)){
                    if([IO.FileInfo]::new($lockPath).Length){throw 'Unexpected image lock contents.'}
                    [void][Ecc.ConfigFiles]::Read($lockPath,$null)
                }
                $lease=[IO.FileStream]::new($lockPath,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None,4096,[IO.FileOptions]::DeleteOnClose)
            }
            catch{Refuse 'Another repair is active or the image cache is read-only.'}
        }
        if($action -eq 'detect'){
            $found=Find-EccGameImageSource -Profile $profile
            if($found.Path){$found.Path=LocalPath $found.Path}
            return @{source=$found.Path;message=$found.Message}
        }
        if($game -eq 'ProjectZomboid' -and !('EccGameImages.PackReader' -as [type])){
            Add-Type -LiteralPath (Join-Path $modules PzImagePack.cs) -ReferencedAssemblies System.Drawing
        }
        # Redirect the existing portable builder's Config\AssetCache to this desktop data root.
        & $builder {param($base) $script:ImageModuleRoot=Join-Path $base Modules} $Root
        $op=[pscustomobject]@{signal=$signal;clock=[Diagnostics.Stopwatch]::StartNew();IsCancellationRequested=$false}
        $op|Add-Member ScriptMethod ThrowIfCancellationRequested {
            if($this.signal.WaitOne(0)){$this.IsCancellationRequested=$true;throw [OperationCanceledException]::new()}
        }
        $op|Add-Member ScriptMethod Report {
            param($message,$done,$total)
            if($this.clock.ElapsedMilliseconds -lt 320){return}
            $this.clock.Restart()
            $step=($message -split ' ')[0]
            if($step -notin 'Finding','Extracting','Reading','Mapping','Unpacking','Installing','Validating','Copying','Resolving'){$step='Scanning'}
            [Console]::WriteLine(('ECC-IMAGE:'+(@{step=$step;done=$done;total=$total}|ConvertTo-Json -Compress)))
        }
        $state=@{Operation=$op}
        try{$built=Invoke-EccGameImageBuild -Profile $profile -SourceFolder $source -State $state}
        catch{
            if($op.IsCancellationRequested -and !$state.Committing){return @{message='Cancelled before installation.';cancelled=$true}}
            if($state.Committing){Refuse 'Image installation failed. Some files may have changed. Check disk space and repair again.'}
            Refuse 'No usable image set could be built. Check the selected client folder and its version.'
        }
        $metadata=''
        if($game -eq 'ProjectZomboid' -and $profile.Prefix -match '^[a-z0-9_-]{1,32}$'){
            try{
                $selected=LocalPath (Join-Path $cache ("ProjectZomboid\desktop-"+$profile.Prefix+".txt"))
                [Ecc.Diagnostics]::AssertPortableWrite($Root,$selected)
                $dir=[IO.Path]::GetDirectoryName($selected)
                $leaf=[IO.Path]::GetFileName($selected)
                $value=ConvertTo-DesktopImageSource $source
                if([IO.File]::Exists($selected)){
                    $current=[Ecc.ConfigFiles]::Read($selected,$null)
                    [void][Ecc.ConfigFiles]::Save($dir,$leaf,$value,$current.Hash,65001,$false,$null)
                }else{
                    [void][Ecc.ConfigFiles]::Create($dir,$leaf,$value,$null)
                }
            }catch{$metadata=' Could not remember the script source.'}
        }
        if($game -eq 'Minecraft' -and $built.Source -match '\.jar$'){
            try{
                $catalog=Get-DesktopSpawnerModule
                $entries=@(& $catalog {param($jar) _GetMinecraftSpawnerItemsFromJar $jar} (LocalPath $built.Source))
                if($entries.Count){
                    $target=LocalPath (Join-Path $cache 'Minecraft\desktop-items.json')
                    [Ecc.Diagnostics]::AssertPortableWrite($Root,$target)
                    $pending=$target+'.'+[guid]::NewGuid().ToString('N')
                    try{
                        [IO.File]::WriteAllText($pending,(ConvertTo-Json -InputObject $entries -Depth 4 -Compress))
                        if([IO.File]::Exists($target)){[IO.File]::Replace($pending,$target,($pending+".bak"));[IO.File]::Delete($pending+".bak")}else{[IO.File]::Move($pending,$target)}
                    }finally{if([IO.File]::Exists($pending)){[IO.File]::Delete($pending)}}
                    $metadata=" Client item names: $($entries.Count)."
                }else{$metadata=' No item names found. Retained the prior catalog.'}
            }catch{$metadata=' Client names unavailable. Retained the prior catalog.'}
        }
        $unresolved=0
        foreach($record in $state.ImageResolutionEvidence.Values){$unresolved+=[int]$record.Latest.unresolved}
        return @{source=$built.Source;message="Installed $($built.Images) images. Warnings: $($built.Warnings.Count). Unresolved references: $unresolved. Stage cleanup: $($built.BuildOutcome.Cleanup).$metadata";images=$built.Images}
    }finally{if($lease){$lease.Dispose()};$signal.Dispose()}
}

function Get-DesktopMinecraftItems($bundled){
    try{
        $file=[IO.FileInfo]::new((LocalPath (Join-Path $Root 'Config\AssetCache\Minecraft\desktop-items.json')))
        if($file.Exists -and $file.Length -le 16MB){
            $entries=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($file.FullName))
            $byId=@{}
            foreach($entry in $entries){if($entry.FullType -match '^minecraft:[a-z0-9_.-]+$' -and $entry.DisplayName){$byId[$entry.FullType]=$entry}}
            foreach($item in $bundled){if(!$byId.ContainsKey($item.FullType)){$byId[$item.FullType]=$item}}
            return $byId.Values | Sort-Object DisplayName
        }
    }catch{}
    return $bundled
}

function Add-DesktopThumbnail($game,$kind,$item,$row){
    $thumbnailClock=[Diagnostics.Stopwatch]::StartNew()
    try{
        # Repaired or imported artwork wins. A partial cache must not hide packaged icons.
        $key="$game/$kind"
        if(!$script:desktopImages.maps.ContainsKey($key)){
            $app=Split-Path $PSScriptRoot
            $indexes=[Collections.Generic.List[object]]::new()
            $script:desktopImages.maps[$key]=$indexes
            $roots=@("$Root\Config\AssetCache\$game","$app\Config\AssetCache\$game","$app\Packaging\CatalogAssets\$game")
            foreach($candidate in ($roots|Select-Object -Unique)){
                try{
                    $base=LocalPath $candidate
                    if([IO.Directory]::Exists($base)){$indexes.Add(@{base=$base})}
                }catch{$row.imageError=$true}
            }
        }
        foreach($index in $script:desktopImages.maps[$key]){
            try{
                Read-DesktopThumbnail $game $kind $item $row $index
                if($row.thumbnail){$row.Remove('imageError');return}
            }catch{$row.imageError=$true}
        }
    }catch{$row.imageError=$true}
    finally{if($script:eccWork){Complete-EccSpan 'Add-DesktopThumbnail' $thumbnailClock ([bool]$row.imageError)}}
}

function Read-DesktopThumbnail($game,$kind,$item,$row,$index){
        # Read each manifest once per page, and only if a higher priority cache missed.
        if(!$index.loaded){
            $index.loaded=$true
            $base=$index.base
            $file='item-texture-manifest.json';$field='ItemTextureByName'
            if($game -eq 'Hytale'){$file='item-icon-manifest.json';$field='ItemIconByName'}
            if($kind -eq 'Vehicle'){$file='vehicle-texture-manifest.json';$field='VehicleTextureByName'}
            if($game -eq 'ProjectZomboid' -and $kind -eq 'Item'){
                try{$index.imported=Get-DesktopImportedMap $base}catch{$index.importError=$true}
            }
            $manifest=[IO.FileInfo]::new((LocalPath (Join-Path $base $file)))
            if($manifest.Exists -and $manifest.Length -le 16MB){
                $index.map=(ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($manifest.FullName))).$field
            }
        }
        $keys=@($item.FullType,$item.IconName,$item.ItemId,$item.ItemName,$item.VehicleName,($item.FullType -replace '^.*[/:.]',''))
        $paths=[Collections.Generic.List[string]]::new()
        foreach($key in $keys){
            if(!$key){continue}
            $value=[string]$index.map.$key
            if($value -match "(?i)(?:^|[\\/])Config[\\/]AssetCache[\\/]$game[\\/](.+)$"){$paths.Add($Matches[1])}
        }
        if($game -eq 'Minecraft'){
            $name=$item.FullType -replace '^minecraft:',''
            if($name -match '^[a-z0-9_.-]+$'){$paths.Add("Items\$name.png")}
        }
        if($game -eq 'Hytale'){
            $segments=$item.FullType.Split('/')
            $paths.Add('Items\'+($segments -join '_')+'.png')
            if($paths.Count -eq 1 -and $index.map -and $segments.Count -gt 1){
                $value=Find-DesktopHytaleIcon $index $segments
                if($value -match '(?i)(?:^|[\\/])Config[\\/]AssetCache[\\/]Hytale[\\/](.+)$'){$paths.Add($Matches[1])}
            }
        }
        if($game -eq 'ProjectZomboid' -and $kind -eq 'Item'){
            foreach($key in $item.IconName,$item.ItemName){
                if($key -match '^[a-z0-9_.-]+$'){
                    if($index.imported){
                        $value=[string]$index.imported[($key -replace '^Item_','' -replace '[^a-z0-9]','')]
                        if($value.StartsWith($index.base+'\',[StringComparison]::OrdinalIgnoreCase)){$paths.Add($value.Substring($index.base.Length+1))}
                    }
                    foreach($ext in 'png','jpg','jpeg'){
                        $paths.Add("ImportedClient\Items\$key.$ext");$paths.Add("ImportedClient\Items\Item_$key.$ext")
                    }
                    $paths.Add("TexturePackItems\Item_$key.png")
                }
            }
        }
        foreach($relative in $paths){
            if($relative -notmatch '\.(png|jpe?g)$' -or $relative -match '\.\.'){continue}
            if(![IO.File]::Exists((Join-Path $index.base $relative))){continue}
            $path=LocalPath (Join-Path $index.base $relative)
            if(!$path.StartsWith($index.base+'\',[StringComparison]::OrdinalIgnoreCase)){continue}
            $file=[IO.FileInfo]::new($path)
            if(!$file.Exists -or $file.Length -gt 16MB){continue}
            if(!('Drawing.Image' -as [type])){Add-Type -AssemblyName System.Drawing}
            $bitmap=$stream=$image=$null
            try{
                $image=[Drawing.Image]::FromFile($path)
                $bitmap=[Drawing.Bitmap]::new($image,56,56)
                $stream=[IO.MemoryStream]::new()
                $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
                $row.thumbnail='data:image/png;base64,'+[Convert]::ToBase64String($stream.ToArray())
                return
            }finally{foreach($resource in $stream,$bitmap,$image){if($resource){$resource.Dispose()}}}
        }
}


