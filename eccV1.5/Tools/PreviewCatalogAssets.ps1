# Private portable builds only. Never copy the cache tree, source paths or mod metadata.
function Get-PreviewCatalogAssets([string]$Root,[switch]$Prepare){
    $source=[IO.Path]::Combine($Root,'Config','AssetCache')
    $dest=[IO.Path]::Combine($Root,'Packaging','CatalogAssets')
    $clock=[Diagnostics.Stopwatch]::StartNew()
    Write-Verbose '[DEBUG] Checking private tool artwork against the approved game folders.'
    try{
        foreach($base in @((Split-Path $source),$source,(Split-Path $dest),$dest)){
            if([IO.Directory]::Exists($base) -and ([IO.File]::GetAttributes($base) -band [IO.FileAttributes]::ReparsePoint)){throw 'Catalog folders must be local directories without links.'}
        }
        foreach($set in @(
            'Minecraft|Items|item-texture-manifest.json|ItemTextureByName|1275|2550'
            'Hytale|Items|item-icon-manifest.json|ItemIconByName|4762|5363'
            'ProjectZomboid|TexturePackItems|item-texture-manifest.json|ItemTextureByName|3458|28885'
            'ProjectZomboid|VehiclePreviews|vehicle-texture-manifest.json|VehicleTextureByName|138|1015'
        )){
            $game,$kind,$manifest,$property,$minimum,$aliases=$set.Split('|')
            $folder="$game\$kind"
            foreach($base in $source,$dest){
                foreach($relative in $game,$folder,"$game\$manifest"){
                    $path="$base\$relative"
                    if($Prepare -and $base -eq $dest -and $relative -eq "$game\$manifest" -and ![IO.File]::Exists($path)){continue}
                    if($Prepare -and $base -eq $dest -and $relative -ne "$game\$manifest"){[void][IO.Directory]::CreateDirectory($path)}
                    if([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint){throw "Linked path in $folder."}
                }
            }
            $mapPath="$source\$game\$manifest"
            if([IO.FileInfo]::new($mapPath).Length -gt 16MB){throw "Oversize $game artwork map."}
            $map=([IO.File]::ReadAllText($mapPath)|ConvertFrom-Json).$property
            $names=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach($file in [IO.DirectoryInfo]::new("$source\$folder").EnumerateFiles('*.png')){
                if($file.Name -notmatch '^[\w .-]+\.png$' -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 8MB){throw "Invalid $folder image."}
                $bytes=[IO.File]::ReadAllBytes($file.FullName)
                if($bytes.Length -lt 24 -or [BitConverter]::ToString($bytes,0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw "Missing PNG header in $folder."}
                $output="$dest\$folder\$($file.Name)"
                if([IO.File]::Exists($output) -and ([IO.File]::GetAttributes($output) -band [IO.FileAttributes]::ReparsePoint)){throw "Linked output in $folder."}
                if($Prepare){[IO.File]::WriteAllBytes($output,$bytes)}
                elseif([IO.FileInfo]::new($output).Length -ne $bytes.Length -or ![string]::Equals([Convert]::ToBase64String($bytes),[Convert]::ToBase64String([IO.File]::ReadAllBytes($output)),[StringComparison]::Ordinal)){throw "Outdated $folder image. Rebuild the private catalog assets."}
                [void]$names.Add("Config\AssetCache\$folder\$($file.Name)")
                "Packaging\CatalogAssets\$folder\$($file.Name)"
            }
            if($names.Count -lt [int]$minimum -or !$map){throw "Incomplete $folder artwork."}
            $count=0
            foreach($alias in $map.PSObject.Properties){
                if($alias.Name -notmatch '^[a-z0-9._ /:-]+$' -or !$names.Contains($alias.Value)){throw "Invalid or missing image reference in $game\$manifest."}
                $count++
            }
            if($count -lt [int]$aliases){throw "Incomplete $folder alias map."}
            # Only ship the lookup table. The local source fingerprints and timestamps stay private.
            $clean=ConvertTo-Json -InputObject @{$property=$map} -Compress -Depth 4
            $output="$dest\$game\$manifest"
            if($Prepare){[IO.File]::WriteAllText($output,$clean,[Text.UTF8Encoding]::new($false))}
            elseif([IO.File]::ReadAllText($output) -cne $clean){throw "Outdated $game\$manifest. Regenerate the private catalog assets."}
            "Packaging\CatalogAssets\$game\$manifest"
            Write-Verbose "[CONTEXT] $folder contains $($names.Count) images and $count lookup aliases."
        }
    }catch{
        Write-Verbose '[ERROR] Artwork verification failed. No package was published.'
        throw
    }finally{Write-Verbose "[PERF] Catalog asset preparation and verification took $($clock.ElapsedMilliseconds) ms."}
}
