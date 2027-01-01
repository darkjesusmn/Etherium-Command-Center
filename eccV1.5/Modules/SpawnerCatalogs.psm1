Import-Module (Join-Path $PSScriptRoot CatalogCache.psm1) -ErrorAction Stop
$script:CatalogState=New-EccCatalogCacheState -Notice {
    param($level,$message)
    if($null -ne $script:CatalogState.Queue){[void]$script:CatalogState.Queue.Enqueue("[$level][Catalog] $message")}
    elseif($level -eq 'WARN'){Write-Warning $message}
    else{Write-Verbose $message}
} -Trace {param($event,$count) _TraceEccCatalogDecision $event $count}
Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1')
Add-Type -AssemblyName System.Drawing,System.IO.Compression,System.IO.Compression.FileSystem
$script:ModuleRoot=$PSScriptRoot
Import-Module (Join-Path $PSScriptRoot 'ImageResolution.psm1') -ErrorAction Stop
function _EnterImageResolution([string]$Role) {
    if($script:ImageResolutionScope){return @{Scope=$script:ImageResolutionScope;Owned=$false}}
    $scope=New-EccImageResolution $Role;$script:ImageResolutionScope=$scope
    @{Scope=$scope;Owned=$true}
}
function _ExitImageResolution($Lease) {
    try{if($Lease.Owned){
        $script:ImageResolutionScope=$null
        Complete-EccImageResolution $Lease.Scope
        if(-not $script:ImageResolutionLast){$script:ImageResolutionLast=@{}}
        $script:ImageResolutionLast[$Lease.Scope.Role]=$Lease.Scope.Receipt
    }}catch{}
}
function _ImageResolutionCount([string]$Counter,[long]$Count=1) {Add-EccImageResolution $script:ImageResolutionScope $Counter $Count}
function _ImageResolutionCaught($Failure,[string]$Counter) {
    if($Failure.Exception.GetBaseException() -is [OperationCanceledException]){_ImageResolutionCount cancelled}
    else{_ImageResolutionCount $Counter}
}
function _ReadImageResolutionManifest {
    param([string]$Path,[string]$Role,[string]$Field)
    $value=Read-EccCatalogCache $script:CatalogState $Role -Locate {param($file) $file} -Arguments @($Path) -Shape object -RequiredField $Field -Resolve {
        param($data) _ResolveEccCachedAssetReferences -Document $data
    }
    switch($script:CatalogState.Slots[$Role+'_read'].Outcome){
        missing {_ImageResolutionCount manifest_missing}
        invalid {_ImageResolutionCount manifest_invalid}
        schema_missing {_ImageResolutionCount manifest_schema_missing}
        unreadable {_ImageResolutionCount manifest_unreadable}
        hit {if($Role -ne 'pz_import'){_ImageResolutionCount manifest_valid}}
    }
    return $value
}

function _TraceEccCatalogDecision {
    param([string]$Event,[long]$Count=0)
    try{if($script:Operation -and $script:Operation.PSObject.Methods['TraceDecision']){$script:Operation.TraceDecision($Event,$Count)}}catch{}
}
function _GuiModuleLog {param($Message,$Level) Write-Verbose $Message}
function _GetWindowsLocalLowPath {
    try {
        $localAppData = [Environment]::GetFolderPath('LocalApplicationData')
        if (-not [string]::IsNullOrWhiteSpace($localAppData)) {
            $appDataRoot = Split-Path -Parent $localAppData
            if (-not [string]::IsNullOrWhiteSpace($appDataRoot)) {
                return (Join-Path $appDataRoot 'LocalLow')
            }
        }
    } catch { }

    if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) {
        return (Join-Path $env:USERPROFILE 'AppData\LocalLow')
    }

    return ''
}

function _ResolveEccCachedAssetPath {
    param([string]$Path,[switch]$Portable)

    if ([string]::IsNullOrWhiteSpace($Path)) { return $Path }
    # Cache-owned paths follow this ECC installation, even if the old copy still exists.
    # Accept both legacy absolute paths and root-relative references.
    if ($Path -notmatch '(?i)(?:^|[\\/])Config[\\/]AssetCache[\\/](?<tail>.+)$') { return $Path }
    $relativePath = $Matches['tail'] -replace '/', '\'
    $cacheRoot = Join-Path (Split-Path -Parent $script:ModuleRoot) 'Config\AssetCache'
    try {
        $root = [System.IO.Path]::GetFullPath($cacheRoot).TrimEnd('\') + '\'
        $resolved = [System.IO.Path]::GetFullPath((Join-Path $root $relativePath))
        if ($resolved.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
            if ($Portable) { return ('Config\AssetCache\' + $resolved.Substring($root.Length)) }
            return $resolved
        }
    } catch { }
    return ''
}

function _ResolveEccCachedAssetReferences {
    param([object]$Document,[switch]$Portable)

    # Only image/cache fields are rebased. Source installs and server profiles are untouched.
    foreach ($entry in @($Document)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ($null -eq $entry) { continue }
        foreach ($field in @('IconPath', 'PreviewPath', 'itemFolder', 'metadataFolder', 'CatalogPath')) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $property = $entry.PSObject.Properties[$field]
            if ($null -ne $property -and $property.Value -is [string]) {
                $property.Value = _ResolveEccCachedAssetPath -Path $property.Value -Portable:$Portable
            }
        }
        foreach ($field in @('ItemTextureByName', 'VehicleTextureByName', 'ItemIconByName')) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $property = $entry.PSObject.Properties[$field]
            if ($null -eq $property -or $null -eq $property.Value) { continue }
            $map = $property.Value
            if ($map -is [System.Collections.IDictionary]) {
                foreach ($key in @($map.Keys)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if ($map[$key] -is [string]) { $map[$key] = _ResolveEccCachedAssetPath -Path $map[$key] -Portable:$Portable }
                }
            } else {
                foreach ($imageProperty in $map.PSObject.Properties) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if ($imageProperty.Value -is [string]) {
                        $imageProperty.Value = _ResolveEccCachedAssetPath -Path $imageProperty.Value -Portable:$Portable
                    }
                }
            }
        }
    }
}

function _ConvertToEccPortableCacheJson {
    param([object]$Document)
    # Keep the operation result and original exception independent of REC.
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='completed'
    try{
        # Clone first: the UI keeps resolved paths; only persisted data becomes relative.
        $copy=ConvertFrom-Json -InputObject (@($Document) | ConvertTo-Json -Depth 12)
        _ResolveEccCachedAssetReferences -Document $copy -Portable
        foreach($entry in @($copy)){
            if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            # Legacy import metadata is not used by catalog lookup; do not retain old cache filenames.
            $entry.PSObject.Properties.Remove('CatalogPath')
            foreach($field in @('SourceRoot','SourceJar','SourceDirectory')){
            if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $property=$entry.PSObject.Properties[$field]
                if($property -and [string]$property.Value -match '^(?:[A-Za-z]:[\\/]|\\\\)'){$property.Value=_GetEccSourceIdentity ([string]$property.Value)}
            }
            $property=$entry.PSObject.Properties['SourceFile']
            if($property -and [string]$property.Value -match '^(?:[A-Za-z]:[\\/]|\\\\)'){
                $value=[string]$property.Value
                $property.Value=if($value -match '(?i)[\\/](media[\\/].+)$'){$Matches[1]}else{[IO.Path]::GetFileName($value)}
            }
        }
        return (@($copy) | ConvertTo-Json -Depth 12)
    }catch{
        $classicOutcome=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{'failed'}
        throw
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('SpawnerCatalogs.psm1','Prepare relative asset references for the portable catalog cache','ECC could not serialize the catalog. Keep the previous cache and check source file names and asset references before rebuilding.',$classicStart,$classicOutcome)}
        }catch{}
    }
}

function _GetEccSourceIdentity {
    param([string]$Path)
    $hash=[Security.Cryptography.SHA256]::Create()
    try{return 'sha256:'+([BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($Path.ToLowerInvariant())))).Replace('-','').ToLowerInvariant()}
    finally{$hash.Dispose()}
}

function _PZSharedNormalizeAssetKey {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $normalized = [string]$Text
    $normalized = $normalized -replace '\\', '/'
    $normalized = [System.IO.Path]::GetFileNameWithoutExtension($normalized)
    $normalized = $normalized -replace '^Item_', ''
    $normalized = $normalized -replace '^items/', ''
    $normalized = $normalized -replace '[^A-Za-z0-9]+', ''
    return $normalized.ToLowerInvariant()
}

function _PZSharedAssetCacheRoot {
    $workspaceRoot = Split-Path -Parent $script:ModuleRoot
    return (Join-Path $workspaceRoot 'Config\AssetCache\ProjectZomboid')
}

function _PZSharedCatalogCacheDirectory {
    Join-Path (_PZSharedAssetCacheRoot) 'Catalogs'
}

function _DesktopPzScriptSignature([string]$Directory) {
    # Portable caches omit the absolute install path. Matching Steam timestamps
    # alone cannot identify the scripts belonging to a particular installation.
    $manifest=[Text.StringBuilder]::new()
    $sha=[Security.Cryptography.SHA256]::Create()
    try {
        $folders=[Collections.Generic.Stack[string]]::new()
        $folders.Push($Directory)
        while($folders.Count){
            $folder=$folders.Pop()
            foreach($child in Get-ChildItem -LiteralPath $folder -ErrorAction Stop | Sort-Object Name){
                if($child.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Linked catalog source.'}
                if($child.PSIsContainer){$folders.Push($child.FullName);continue}
                if($child.Extension -ne '.txt'){continue}
                $stream=[IO.File]::OpenRead($child.FullName)
                try{$digest=[BitConverter]::ToString($sha.ComputeHash($stream))}finally{$stream.Dispose()}
                [void]$manifest.Append($child.FullName.Substring($Directory.Length)).Append('|').AppendLine($digest)
            }
        }
        [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($manifest.ToString())))
    }finally{$sha.Dispose()}
}

function _PzPortableCatalogKey {
    param([string]$CacheKey)
    $signature=(@($CacheKey -split '\|' | Select-Object -Skip 1) -join '|').TrimEnd('|')
    $hash=[Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($signature)))).Replace('-','').ToLowerInvariant() }
    finally { $hash.Dispose() }
}

function _PZSharedCatalogCachePath {
    param(
        [string]$CatalogName,
        [string]$CacheKey
    )

    $safeName = if ([string]::IsNullOrWhiteSpace($CatalogName)) { 'catalog' } else { $CatalogName }
    $safeKey = _PzPortableCatalogKey $CacheKey
    return (Join-Path (_PZSharedCatalogCacheDirectory) "$safeName-$safeKey.json")
}

function _PZSharedFindCatalogCacheFallbackPath {
    param(
        [string]$CatalogName,
        [string]$CacheKey
    )

    if ([string]::IsNullOrWhiteSpace($CatalogName) -or [string]::IsNullOrWhiteSpace($CacheKey)) { return $null }

    $cacheDir = _PZSharedCatalogCacheDirectory
    if (-not (Test-Path -LiteralPath $cacheDir)) { return $null }

    $cacheParts = @($CacheKey -split '\|')
    if ($cacheParts.Count -eq 0) { return $null }

    $gameRoot = if (@($cacheParts).Count -gt 0) { [string]$cacheParts[0] } else { '' }
    if ([string]::IsNullOrWhiteSpace($gameRoot)) { return $null }

    $safeRootPrefix = $gameRoot -replace '[^A-Za-z0-9\-_\.]+', '_'
    if ([string]::IsNullOrWhiteSpace($safeRootPrefix)) { return $null }

    $namePrefix = "$CatalogName-$safeRootPrefix"
    $matches = @(
        Get-ChildItem -LiteralPath $cacheDir -Filter "$CatalogName-*.json" -File -ErrorAction Stop |
            Where-Object { $_.BaseName -like "$namePrefix*" } |
            Sort-Object LastWriteTimeUtc -Descending
    )

    if ($matches.Count -gt 0) { return $matches[0].FullName }

    # A moved Steam library can reuse a cache only when its script/asset signature matches.
    $leaf = [System.IO.Path]::GetFileName($gameRoot.TrimEnd('\', '/'))
    $signature = ($cacheParts | Select-Object -Skip 1) -join '|'
    if (-not [string]::IsNullOrWhiteSpace($leaf) -and $signature -match '[1-9][0-9]+') {
        $portableSuffix = (($leaf + '|' + $signature) -replace '[^A-Za-z0-9\-_\.]+', '_').TrimEnd('_')
        $portableMatch = Get-ChildItem -LiteralPath $cacheDir -Filter "$CatalogName-*.json" -File -ErrorAction Stop |
            Where-Object { $_.BaseName.EndsWith('_' + $portableSuffix, [System.StringComparison]::OrdinalIgnoreCase) } |
            Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
        if ($portableMatch) { return $portableMatch.FullName }
    }
    return $null
}

function _PZSharedLoadCatalogCache {
    param([string]$CatalogName,[string]$CacheKey)
    $role=if($CatalogName -eq 'pz-vehicle-catalog'){'pz_vehicle_lookup'}else{'pz_item_lookup'}
    Read-EccCatalogCache $script:CatalogState $role -Arguments @($CatalogName,$CacheKey) -Shape pz -Locate {
        param($name,$key) _PZSharedCatalogCachePath $name $key
    } -Fallback {
        param($name,$key) _PZSharedFindCatalogCacheFallbackPath $name $key
    } -Resolve {param($data) _ResolveEccCachedAssetReferences -Document $data}
}

function _PZSharedLoadImportedItemTextureMap {
    param($LocalImport=$null)
    $cacheRoot = _PZSharedAssetCacheRoot
    $importRoot=Join-Path $cacheRoot 'ImportedClient'
    if($LocalImport){$importManifest=$LocalImport}
    else{
        $direct=_ReadImageResolutionManifest (Join-Path $cacheRoot 'item-texture-manifest.json') pz_manifest ItemTextureByName
        if($direct){return $direct}
        $importManifest=_ReadImageResolutionManifest (Join-Path $importRoot 'import-manifest.json') pz_import
    }
    if(!$importManifest){return $null}
    try {
        $itemFolder = [string]$importManifest.itemFolder
        $metadataFolder = [string]$importManifest.metadataFolder
        $itemXmlPath = if (-not [string]::IsNullOrWhiteSpace($metadataFolder)) { Join-Path $metadataFolder 'items.xml' } else { '' }
        if ([string]::IsNullOrWhiteSpace($itemFolder) -or -not (Test-Path -LiteralPath $itemFolder)) { return $null }

        $fileByKey = @{}
        foreach ($file in @(Get-ChildItem -LiteralPath $itemFolder -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            foreach ($key in @(
                $file.BaseName.ToLowerInvariant(),
                (_PZSharedNormalizeAssetKey $file.BaseName)
            ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
                if (-not $fileByKey.ContainsKey($key)) {
                    $fileByKey[$key] = $file.FullName
                }
            }
        }

        $map = @{}
        if (-not [string]::IsNullOrWhiteSpace($itemXmlPath) -and (Test-Path -LiteralPath $itemXmlPath)) {
            if($LocalImport){
                $settings=[Xml.XmlReaderSettings]::new()
                $settings.DtdProcessing='Prohibit'
                $settings.MaxCharactersInDocument=16MB
                $reader=[Xml.XmlReader]::Create($itemXmlPath,$settings)
                try{$itemXml=[xml]::new();$itemXml.Load($reader)}finally{$reader.Dispose()}
            }else{[xml]$itemXml = Get-Content -LiteralPath $itemXmlPath -ErrorAction Stop}
            foreach ($node in @($itemXml.itemManager.m_Items)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $textureRef = [string]$node.m_Texture
                $modelRef = [string]$node.m_Model
                if ([string]::IsNullOrWhiteSpace($textureRef)) { continue }

                $resolvedPath = $null
                foreach ($key in @(
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_PZSharedNormalizeAssetKey $textureRef)
                ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
                    if ($fileByKey.ContainsKey($key)) {
                        $resolvedPath = $fileByKey[$key]
                        break
                    }
                }
                if (-not $resolvedPath) { continue }

                $itemKeys = @(
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_PZSharedNormalizeAssetKey $textureRef)
                )
                if (-not [string]::IsNullOrWhiteSpace($modelRef)) {
                    $itemKeys += ([System.IO.Path]::GetFileName($modelRef)).ToLowerInvariant()
                    $itemKeys += (_PZSharedNormalizeAssetKey $modelRef)
                }

                foreach ($key in ($itemKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if (-not $map.ContainsKey($key)) {
                        $map[$key] = $resolvedPath
                    }
                }
            }
        }

        $manifest = [ordered]@{
            SourceRoot = if ($importManifest.PSObject.Properties.Name -contains 'sourceRoot') { [string]$importManifest.sourceRoot } else { $importRoot }
            SourceTicks = if ($importManifest.PSObject.Properties.Name -contains 'importedAt') { [string]$importManifest.importedAt } else { '' }
            UpdatedAt = if ($importManifest.PSObject.Properties.Name -contains 'importedAt') { [string]$importManifest.importedAt } else { (Get-Date).ToString('o') }
            ItemTextureByName = $map
        }
        _ImageResolutionCount manifest_valid
        return [pscustomobject]$manifest
    } catch {
        if($_.Exception.GetBaseException() -is [OperationCanceledException]){throw}
        _ImageResolutionCaught $_ manifest_unreadable
        return $null
    }
}

function _PZSharedLoadVehicleTextureMap {
    $manifestPath=Join-Path (_PZSharedAssetCacheRoot) 'vehicle-texture-manifest.json'
    _ReadImageResolutionManifest $manifestPath pz_vehicle_manifest VehicleTextureByName
}

function _PZSharedResolveVehiclePreviewPath {
    param(
        [string]$FullType,
        [string]$VehicleName,
        [string]$DisplayName,
        [object]$VehicleManifest
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan1 = [Ecc.Diagnostics]::Begin('function:_PZSharedResolveVehiclePreviewPath', 'SpawnerCatalogs.psm1:344', $null)
        try {
        if ($null -eq $VehicleManifest -or -not $VehicleManifest.VehicleTextureByName) { _ImageResolutionCount optional_absent;return $null }

    $candidateKeys = @(
        $FullType,
        $VehicleName,
        $DisplayName,
        (_PZSharedNormalizeAssetKey $FullType),
        (_PZSharedNormalizeAssetKey $VehicleName),
        (_PZSharedNormalizeAssetKey $DisplayName)
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique

    foreach ($key in @($candidateKeys)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        try {
            $candidate = $null
            $vehicleTextureMap = $VehicleManifest.VehicleTextureByName
            if ($vehicleTextureMap -is [System.Collections.IDictionary]) {
                if ($vehicleTextureMap.Contains($key)) {
                    $candidate = $vehicleTextureMap[$key]
                }
            } else {
                $prop = $vehicleTextureMap.PSObject.Properties[$key]
                if ($null -ne $prop) {
                    $candidate = $prop.Value
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate)) {
                _ImageResolutionCount lookup_direct
                return [string]$candidate
            }
        } catch {_ImageResolutionCaught $_ lookup_failed}
    }

    _ImageResolutionCount lookup_miss
    return $null

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan1, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan1) }
    }

function _PZSharedGetImportedItemImageIndex {
    if ($null -eq $script:ProjectZomboidImportedItemImageIndexCache) {
        $script:ProjectZomboidImportedItemImageIndexCache = $null
    }
    if ($script:ProjectZomboidImportedItemImageIndexCache) {
        return $script:ProjectZomboidImportedItemImageIndexCache
    }

    $itemRoot = Join-Path (_PZSharedAssetCacheRoot) 'ImportedClient\Items'
    $index = @{
        Exact = @{}
        Normalized = @{}
    }
    if (-not (Test-Path -LiteralPath $itemRoot)) {
        _ImageResolutionCount optional_absent
        $script:ProjectZomboidImportedItemImageIndexCache = $index
        return $index
    }

    $indexReadErrors=@()
    foreach ($file in @(Get-ChildItem -LiteralPath $itemRoot -Recurse -File -ErrorAction SilentlyContinue -ErrorVariable indexReadErrors | Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        foreach ($key in @(
            $file.BaseName.ToLowerInvariant(),
            (_PZSharedNormalizeAssetKey $file.BaseName)
        ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
            if (-not $index.Exact.ContainsKey($key)) { $index.Exact[$key] = $file.FullName }
            if (-not $index.Normalized.ContainsKey($key)) { $index.Normalized[$key] = $file.FullName }
        }
    }

    if($indexReadErrors.Count){_ImageResolutionCount lookup_failed $indexReadErrors.Count}
    $script:ProjectZomboidImportedItemImageIndexCache = $index
    return $index
}

function _PZSharedFindImportedItemImageByPattern {
    param([string[]]$Patterns)

    $itemRoot = Join-Path (_PZSharedAssetCacheRoot) 'ImportedClient\Items'
    if (-not (Test-Path -LiteralPath $itemRoot)) { return $null }

    foreach ($pattern in @($Patterns | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        try {
            $match = Get-ChildItem -LiteralPath $itemRoot -Recurse -File -ErrorAction SilentlyContinue |
                Where-Object { $_.BaseName -like $pattern } |
                Sort-Object FullName |
                Select-Object -First 1
            if ($match) { return $match.FullName }
        } catch { }
    }

    return $null
}

function _PZSharedResolveItemPreviewPath {
    param(
        [string]$ItemName,
        [string]$IconName,
        [object]$AssetManifest
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan2 = [Ecc.Diagnostics]::Begin('function:_PZSharedResolveItemPreviewPath', 'SpawnerCatalogs.psm1:447', $null)
        try {
        $candidateKeys = @(
        $IconName,
        $ItemName,
        (_PZSharedNormalizeAssetKey $IconName),
        (_PZSharedNormalizeAssetKey $ItemName),
        ("items/{0}" -f [string]$IconName).ToLowerInvariant(),
        ("items/{0}" -f [string]$ItemName).ToLowerInvariant(),
        (_PZSharedNormalizeAssetKey ("items/{0}" -f [string]$IconName)),
        (_PZSharedNormalizeAssetKey ("items/{0}" -f [string]$ItemName)),
        ("Item_{0}" -f [string]$IconName).ToLowerInvariant(),
        ("Item_{0}" -f [string]$ItemName).ToLowerInvariant(),
        (_PZSharedNormalizeAssetKey ("Item_{0}" -f [string]$IconName)),
        (_PZSharedNormalizeAssetKey ("Item_{0}" -f [string]$ItemName))
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique

    if ($AssetManifest -and $AssetManifest.ItemTextureByName) {
        foreach ($key in @($candidateKeys)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            try {
                $candidate = $AssetManifest.ItemTextureByName.$key
                if (-not [string]::IsNullOrWhiteSpace($candidate) -and (Test-Path -LiteralPath $candidate)) {
                    _ImageResolutionCount lookup_direct
                    return [string]$candidate
                }
            } catch {_ImageResolutionCaught $_ lookup_failed}
        }
    }

    $importedIndex = _PZSharedGetImportedItemImageIndex
    foreach ($key in @($candidateKeys)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ($importedIndex.Exact.ContainsKey($key)) {
            _ImageResolutionCount lookup_fallback
            return [string]$importedIndex.Exact[$key]
        }
        if ($importedIndex.Normalized.ContainsKey($key)) {
            _ImageResolutionCount lookup_fallback
            return [string]$importedIndex.Normalized[$key]
        }
    }

    foreach ($alt in @(
        ($IconName -replace 'loose$', ''),
        ($IconName -replace '\d+loose$', ''),
        ($IconName -replace '\d+$', ''),
        ($ItemName -replace 'Bullets$', ''),
        ($ItemName -replace 'Carton$', ''),
        ($ItemName -replace 'Box$', '')
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
        foreach ($key in @(
            $alt.ToLowerInvariant(),
            (_PZSharedNormalizeAssetKey $alt)
        ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
            if ($importedIndex.Exact.ContainsKey($key)) {
                _ImageResolutionCount lookup_fallback
                return [string]$importedIndex.Exact[$key]
            }
            if ($importedIndex.Normalized.ContainsKey($key)) {
                _ImageResolutionCount lookup_fallback
                return [string]$importedIndex.Normalized[$key]
            }
        }
    }

    $patternPath = _PZSharedFindImportedItemImageByPattern -Patterns @(
        ("{0}_*" -f [string]$IconName),
        ("*{0}" -f [string]$IconName),
        ("{0}_*" -f [string]$ItemName),
        ("*{0}" -f [string]$ItemName),
        ("*{0}*" -f [string]($IconName -replace 'loose$', '')),
        ("*{0}*" -f [string]($ItemName -replace 'Bullets$', ''))
    )
    if (-not [string]::IsNullOrWhiteSpace($patternPath)) {
        _ImageResolutionCount lookup_fallback
        return $patternPath
    }

    _ImageResolutionCount lookup_miss
    return $null

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan2, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan2) }
    }

function _MinecraftSharedAssetCacheRoot {
    $workspaceRoot = Split-Path -Parent $script:ModuleRoot
    $dir = Join-Path $workspaceRoot 'Config\AssetCache\Minecraft'
    if (-not (Test-Path -LiteralPath $dir)) {
        Assert-EccCachePath $dir
        [void][IO.Directory]::CreateDirectory($dir)
    }
    return $dir
}

function _MinecraftSharedCatalogCacheDirectory {
    Join-Path (_MinecraftSharedAssetCacheRoot) 'Catalogs'
}

function _MinecraftSharedCatalogCachePath {
    param(
        [string]$CatalogName,
        [string]$CacheKey
    )

    $safeName = if ([string]::IsNullOrWhiteSpace($CatalogName)) { 'catalog' } else { $CatalogName }
    $safeKey = (_GetEccSourceIdentity $CacheKey).Substring(7)
    return (Join-Path (_MinecraftSharedCatalogCacheDirectory) "$safeName-$safeKey.json")
}

function _MinecraftSharedLoadCatalogCache {
    param([string]$CatalogName,[string]$CacheKey)
    Read-EccCatalogCache $script:CatalogState minecraft -Arguments @($CatalogName,$CacheKey) -Locate {
        param($name,$key) _MinecraftSharedCatalogCachePath $name $key
    }
}

function _MinecraftSharedSaveCatalogCache {
    param([string]$CatalogName,[string]$CacheKey,[object[]]$Entries)
    Write-EccCatalogCache $script:CatalogState minecraft -Arguments @($CatalogName,$CacheKey) -Document $Entries -Locate {
        param($name,$key) _MinecraftSharedCatalogCachePath $name $key
    } -Serialize {param($data) _ConvertToEccPortableCacheJson -Document $data}
}

function _GetMinecraftSpawnerCacheKey {
    param([hashtable]$Profile)

    # This catalog is bundled with ECC and uses the shared image manifest.
    return 'bundled-vanilla'
}

function _GetMinecraftSpawnerJarCandidates {
    param([hashtable]$Profile)

    $candidates = New-Object 'System.Collections.Generic.List[string]'
    $seen = @{}

    $addCandidate = {
        param([string]$Path)
        if ([string]::IsNullOrWhiteSpace($Path)) { return }
        try {
            $resolved = [System.IO.Path]::GetFullPath($Path)
        } catch {
            $resolved = $Path
        }
        if (-not (Test-Path -LiteralPath $resolved)) { return }
        $key = $resolved.ToLowerInvariant()
        if ($seen.ContainsKey($key)) { return }
        $seen[$key] = $true
        $candidates.Add($resolved) | Out-Null
    }.GetNewClosure()

    $gameRoot = ''
    try { $gameRoot = [string]$Profile.FolderPath } catch { $gameRoot = '' }
    $executable = ''
    try { $executable = [string]$Profile.Executable } catch { $executable = '' }

    if (-not [string]::IsNullOrWhiteSpace($executable)) {
        if ([System.IO.Path]::IsPathRooted($executable)) {
            & $addCandidate $executable
        } elseif (-not [string]::IsNullOrWhiteSpace($gameRoot)) {
            & $addCandidate (Join-Path $gameRoot $executable)
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($gameRoot) -and (Test-Path -LiteralPath $gameRoot)) {
        try {
            $localJarMatches = @(
                Get-ChildItem -LiteralPath $gameRoot -File -Filter *.jar -ErrorAction SilentlyContinue |
                    Sort-Object LastWriteTimeUtc -Descending
            )
            foreach ($match in $localJarMatches) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                & $addCandidate $match.FullName
            }
        } catch { }
    }

    $appData = [Environment]::GetFolderPath('ApplicationData')
    if (-not [string]::IsNullOrWhiteSpace($appData)) {
        $versionsRoot = Join-Path $appData '.minecraft\versions'
        if (Test-Path -LiteralPath $versionsRoot) {
            try {
                $clientJarMatches = @(
                    Get-ChildItem -LiteralPath $versionsRoot -Recurse -File -Filter *.jar -ErrorAction SilentlyContinue |
                        Where-Object {
                            $_.DirectoryName -like '*\.minecraft\versions\*' -and
                            $_.BaseName -notmatch '(?i)server'
                        } |
                        Sort-Object LastWriteTimeUtc -Descending
                )
                foreach ($match in $clientJarMatches) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    & $addCandidate $match.FullName
                }
            } catch { }
        }
    }

    return @($candidates.ToArray())
}

function _GetMinecraftSpawnerDisplayCategory {
    param(
        [string]$ItemId,
        [string]$ModelPath = ''
    )

    if ([string]::IsNullOrWhiteSpace($ItemId)) { return 'Items' }

    $id = $ItemId.ToLowerInvariant()
    if ($id -like '*_spawn_egg') { return 'Spawn Eggs' }
    if ($id -like 'music_disc_*') { return 'Music Discs' }
    if ($id -like '*_boat' -or $id -like '*_chest_boat' -or $id -like 'raft' -or $id -like '*_chest_raft') { return 'Boats' }
    if ($id -like '*_minecart') { return 'Minecarts' }
    if ($id -match '_(sword|axe|pickaxe|shovel|hoe)$' -or $id -in @('bow','crossbow','trident','mace','fishing_rod','shears','flint_and_steel','compass','recovery_compass','clock')) { return 'Tools and Combat' }
    if ($id -match '_(helmet|chestplate|leggings|boots)$' -or $id -like '*horse_armor' -or $id -eq 'elytra' -or $id -eq 'shield') { return 'Armor and Gear' }
    if ($id -match '_(door|trapdoor|fence|fence_gate|planks|slab|stairs|log|wood|stem|hyphae|pressure_plate|button|sign|hanging_sign|bed|banner)$' -or
        $id -match '^(oak|spruce|birch|jungle|acacia|dark_oak|mangrove|cherry|bamboo|crimson|warped|pale_oak)_' -or
        $id -match '_(bricks|wall|glass|pane|terracotta|concrete|concrete_powder|wool|carpet)$' -or
        $id -match '^(stone|cobblestone|andesite|diorite|granite|deepslate|tuff|calcite|basalt|blackstone|sandstone|red_sandstone|prismarine|purpur|quartz|obsidian|crying_obsidian|netherrack|end_stone)$') { return 'Blocks and Building' }
    if ($id -match '(apple|bread|beef|porkchop|chicken|mutton|rabbit|cod|salmon|tropical_fish|potato|carrot|beetroot|melon_slice|cookie|pumpkin_pie|stew|soup|berries|fruit|cake|pie|golden_apple|enchanted_golden_apple|chorus_fruit|rotten_flesh|dried_kelp|honey_bottle|milk_bucket)$' -or
        $id -match '^(cooked_|baked_)' -or
        $id -match '^suspicious_stew$') { return 'Food' }
    if ($id -match '(redstone|repeater|comparator|observer|hopper|dispenser|dropper|piston|lever|daylight_detector|target|sculk_sensor|calibrated_sculk_sensor|tripwire_hook|detector_rail|activator_rail|powered_rail|rail|lightning_rod)$') { return 'Redstone and Logic' }
    if ($id -match '(bucket|saddle|lead|name_tag|spyglass|brush|goat_horn|totem_of_undying|ender_pearl|ender_eye|firework|fire_charge|wind_charge|snowball|egg)$') { return 'Utility and Travel' }
    if ($id -match '(ingot|diamond|emerald|lapis|redstone|coal|charcoal|quartz|amethyst|shard|scrap|netherite|raw_|nugget)$' -or
        $id -match '(stick|string|feather|leather|rabbit_hide|paper|book|enchanted_book|writable_book|written_book|ink_sac|glow_ink_sac|slime_ball|magma_cream|blaze_rod|blaze_powder|ghast_tear|gunpowder|phantom_membrane|echo_shard|trial_key|ominous_trial_key|heavy_core)$') { return 'Materials' }
    if ($id -match '^(grass_block|dirt|coarse_dirt|rooted_dirt|podzol|mycelium|farmland|sand|red_sand|gravel|clay|mud|soul_sand|soul_soil|moss_block|moss_carpet|short_grass|fern|dead_bush|vine|sugar_cane|bamboo|cactus|kelp|seagrass|torchflower|pitcher_plant|sunflower|lilac|rose_bush|peony|allium|azure_bluet|blue_orchid|cornflower|dandelion|poppy|oxeye_daisy|pink_tulip|red_tulip|orange_tulip|white_tulip|wither_rose|spore_blossom|glow_berries|sweet_berries|wheat_seeds|beetroot_seeds|melon_seeds|pumpkin_seeds|nether_wart|cocoa_beans|lily_pad)$') { return 'Nature and Farming' }

    return 'Items'
}

function _GetMinecraftSpawnerDisplayName {
    param(
        [string]$ItemId,
        [hashtable]$LangMap
    )

    if ([string]::IsNullOrWhiteSpace($ItemId)) { return 'Unknown Item' }

    $langKeys = @(
        "item.minecraft.$ItemId",
        "block.minecraft.$ItemId"
    )

    foreach ($key in $langKeys) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ($LangMap.ContainsKey($key) -and -not [string]::IsNullOrWhiteSpace([string]$LangMap[$key])) {
            return [string]$LangMap[$key]
        }
    }

    return (($ItemId -split '_') | ForEach-Object {
        if ([string]::IsNullOrWhiteSpace($_)) { return '' }
        if ($_.Length -le 1) { return $_.ToUpperInvariant() }
        return ($_.Substring(0,1).ToUpperInvariant() + $_.Substring(1))
    }) -join ' '
}

function _GetMinecraftSpawnerItemsFromJar {
    param([string]$JarPath)

    if ([string]::IsNullOrWhiteSpace($JarPath) -or -not (Test-Path -LiteralPath $JarPath)) { return @() }

    try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue } catch { }

    $archive = $null
    $langMap = @{}
    $itemIdMap = @{}
    try {
        $archive = [System.IO.Compression.ZipFile]::OpenRead($JarPath)

        foreach ($entry in @($archive.Entries)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $fullName = [string]$entry.FullName
            if ($fullName -match '^assets/minecraft/models/item/(?<id>[^/]+)\.json$') {
                $itemId = [string]$Matches['id']
                if (-not [string]::IsNullOrWhiteSpace($itemId) -and $itemId -notlike 'template_*') {
                    $itemIdMap[$itemId.ToLowerInvariant()] = $fullName
                }
            }
        }

        $langEntry = @($archive.Entries | Where-Object { [string]$_.FullName -ieq 'assets/minecraft/lang/en_us.json' } | Select-Object -First 1)
        if ($langEntry.Count -gt 0 -and $langEntry[0]) {
            $reader = $null
            try {
                $reader = New-Object System.IO.StreamReader($langEntry[0].Open())
                $langRaw = $reader.ReadToEnd()
                if (-not [string]::IsNullOrWhiteSpace($langRaw)) {
                    $langJson = $langRaw | ConvertFrom-Json -ErrorAction Stop
                    foreach ($prop in $langJson.PSObject.Properties) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                        $langMap[[string]$prop.Name] = [string]$prop.Value
                    }
                }
            } finally {
                if ($reader) { $reader.Dispose() }
            }
        }
    } catch {
        if($_.Exception.GetBaseException() -is [OperationCanceledException]){throw}
        Set-EccCacheObservation $script:CatalogState minecraft_jar read unreadable
        return @()
    } finally {
        if ($archive) { $archive.Dispose() }
    }

    $items = New-Object 'System.Collections.Generic.List[object]'
    foreach ($itemId in @($itemIdMap.Keys | Sort-Object)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ($itemId -in @('air','cave_air','void_air')) { continue }
        $displayName = _GetMinecraftSpawnerDisplayName -ItemId $itemId -LangMap $langMap
        $category = _GetMinecraftSpawnerDisplayCategory -ItemId $itemId -ModelPath $itemIdMap[$itemId]
        $fullType = "minecraft:$itemId"
        $listText = '{0,-34} {1}' -f $displayName, $fullType
        $items.Add([pscustomobject]@{
            DisplayName     = $displayName
            FullType        = $fullType
            ItemId          = $itemId
            DisplayCategory = $category
            ListText        = $listText
            IconPath        = ''
        }) | Out-Null
    }

    Set-EccCacheObservation $script:CatalogState minecraft_jar read hit $items.Count
    Set-EccCacheObservation $script:CatalogState minecraft_jar read hit $items.Count
    return @($items.ToArray())
}

function _ReadBundledMinecraftSpawnerCatalogRaw {
    $workspaceRoot = Split-Path -Parent $script:ModuleRoot
    $catalogPath = Join-Path $workspaceRoot 'Config\MinecraftVanillaItemCatalog.json'
    if (!$script:BundledMinecraftSpawnerCatalog){
        $script:BundledMinecraftSpawnerCatalog=@(Read-EccCatalogCache $script:CatalogState minecraft_bundle -Locate {param($file) $file} -Arguments @($catalogPath) | Where-Object {$null -ne $_})
    }
    return @($script:BundledMinecraftSpawnerCatalog)
}

function _LoadBundledMinecraftSpawnerCatalog {
    param([hashtable]$Profile = $null)

    $rawItems = @(_ReadBundledMinecraftSpawnerCatalogRaw)
    _TraceEccCatalogDecision 'catalog-minecraft-bundled' $rawItems.Count
    if ($rawItems.Count -le 0) { return @() }

    $manifest = _MinecraftSharedLoadItemTextureManifest
    if ($null -eq $manifest) {
        _TraceEccCatalogDecision 'catalog-icon-cache-rebuild'
        $syncProfile = if ($null -ne $Profile) { $Profile } else { @{ FolderPath = ''; KnownGame = 'Minecraft' } }
        $manifest = _SyncMinecraftItemAssetCache -Profile $syncProfile
        if ($null -eq $manifest) {
            $manifest = _MinecraftSharedLoadItemTextureManifest
        }
        if($null -eq $manifest){_TraceEccCatalogDecision 'catalog-icon-cache-unavailable'}
    }else{_TraceEccCatalogDecision 'catalog-icon-cache-hit'}

    $itemsWithIcons = New-Object 'System.Collections.Generic.List[object]'
    foreach ($item in @($rawItems)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $itemClone = [pscustomobject]@{}
        foreach ($prop in $item.PSObject.Properties) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            try {
                $itemClone | Add-Member -NotePropertyName $prop.Name -NotePropertyValue $prop.Value -Force
            } catch { }
        }
        $resolvedIconPath = _MinecraftSharedResolveItemPreviewPath -ItemId ([string]$itemClone.ItemId) -FullType ([string]$itemClone.FullType) -Manifest $manifest
        if ($itemClone.PSObject.Properties.Name -notcontains 'IconPath') {
            $itemClone | Add-Member -NotePropertyName IconPath -NotePropertyValue $resolvedIconPath -Force
        } else {
            $itemClone.IconPath = $resolvedIconPath
        }
        $itemsWithIcons.Add($itemClone) | Out-Null
    }

    return @($itemsWithIcons.ToArray())
}

function _MinecraftSharedItemTextureManifestPath {
    return (Join-Path (_MinecraftSharedAssetCacheRoot) 'item-texture-manifest.json')
}

function _MinecraftSharedItemTextureDirectory {
    $dir = Join-Path (_MinecraftSharedAssetCacheRoot) 'Items'
    if (-not (Test-Path -LiteralPath $dir)) {
        Assert-EccCachePath $dir
        [void][IO.Directory]::CreateDirectory($dir)
    }
    return $dir
}

function _MinecraftSharedLoadItemTextureManifest {
    _ReadImageResolutionManifest (_MinecraftSharedItemTextureManifestPath) minecraft_manifest ItemTextureByName
}

function _MinecraftSharedResolveItemPreviewPath {
    param(
        [string]$ItemId,
        [string]$FullType = '',
        [object]$Manifest = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan3 = [Ecc.Diagnostics]::Begin('function:_MinecraftSharedResolveItemPreviewPath', 'SpawnerCatalogs.psm1:894', $null)
        try {
        if ([string]::IsNullOrWhiteSpace($ItemId) -and [string]::IsNullOrWhiteSpace($FullType)) {_ImageResolutionCount optional_absent;return $null }
    if ($null -eq $Manifest) {
        $Manifest = _MinecraftSharedLoadItemTextureManifest
    }
    if ($null -eq $Manifest -or -not $Manifest.ItemTextureByName) {_ImageResolutionCount optional_absent;return $null }

    $map = $Manifest.ItemTextureByName
    $candidateKeys = @(
        $ItemId,
        $FullType,
        ($FullType -replace '^minecraft:', '')
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique

    foreach ($key in @($candidateKeys)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        try {
            $candidate = $null
            if ($map -is [System.Collections.IDictionary]) {
                if ($map.Contains($key)) { $candidate = $map[$key] }
            } else {
                $prop = $map.PSObject.Properties[$key]
                if ($null -ne $prop) { $candidate = $prop.Value }
            }
            if (-not [string]::IsNullOrWhiteSpace([string]$candidate) -and (Test-Path -LiteralPath $candidate)) {
                _ImageResolutionCount lookup_direct
                return [string]$candidate
            }
        } catch {_ImageResolutionCaught $_ lookup_failed}
    }

    _ImageResolutionCount lookup_miss
    return $null

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan3, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan3) }
    }

function _ReadBundledHytaleSpawnerCatalogRaw {
    $workspaceRoot = Split-Path -Parent $script:ModuleRoot
    $catalogPath = Join-Path $workspaceRoot 'Config\HytaleVanillaItemCatalog.json'
    if (!$script:BundledHytaleSpawnerCatalog){
        $script:BundledHytaleSpawnerCatalog=@(Read-EccCatalogCache $script:CatalogState hytale_bundle -Locate {param($file) $file} -Arguments @($catalogPath) | Where-Object {$null -ne $_})
    }
    return @($script:BundledHytaleSpawnerCatalog)
}

function _HytaleSharedAssetCacheRoot {
    $workspaceRoot = Split-Path -Parent $script:ModuleRoot
    return (Join-Path $workspaceRoot 'Config\AssetCache\Hytale')
}

function _HytaleSharedItemTextureDirectory {
    $dir = Join-Path (_HytaleSharedAssetCacheRoot) 'Items'
    if (-not (Test-Path -LiteralPath $dir)) {
        Assert-EccCachePath $dir
        [void][IO.Directory]::CreateDirectory($dir)
    }
    return $dir
}

function _HytaleSharedItemIconManifestPath {
    return (Join-Path (_HytaleSharedAssetCacheRoot) 'item-icon-manifest.json')
}

function _HytaleSharedLoadItemIconManifest {
    _ReadImageResolutionManifest (_HytaleSharedItemIconManifestPath) hytale_manifest ItemIconByName
}

function _GetHytaleSpawnerIconRoots {
    param([hashtable]$Profile = $null)

    $roots = New-Object 'System.Collections.Generic.List[string]'
    $candidates = @()
    try {
        if ($Profile) {
            $candidates += [string]$Profile.FolderPath
            $candidates += [string]$Profile.ConfigRoot
        }
    } catch { }

    foreach ($candidate in @($candidates | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        try {
            $full = [System.IO.Path]::GetFullPath($candidate)
            if (Test-Path -LiteralPath $full) {
                $roots.Add($full) | Out-Null
            }
        } catch { }
    }

    return @($roots)
}

function _GetHytaleSpawnerIconCategoryHints {
    param([string]$Category)

    switch ($Category) {
        'Armors'      { return @('armor') }
        'Weapons'     { return @('weapon') }
        'Tools'       { return @('tool') }
        'Projectiles' { return @('projectile') }
        'Back'        { return @('backpack', 'cape', 'quiver', 'armor') }
        'Consumables' { return @('food', 'bandage', 'potion', 'scroll', 'recipe', 'consumable') }
        'Ingredients' { return @('ingredient') }
        'Torch'       { return @('torch') }
        'Vehicles'    { return @('vehicle', 'cart', 'boat', 'glider') }
        default       { return @() }
    }
}

function _GetHytaleSpawnerIconTokenScore {
    param(
        [string[]]$ItemSegments,
        [string]$Category,
        [string[]]$IconTokens,
        [string]$IconBaseName
    )

    $score = 0
    $segmentTokens = New-Object 'System.Collections.Generic.List[string]'
    foreach ($segment in @($ItemSegments)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        foreach ($token in @(([string]$segment).ToLowerInvariant().Split('_') | Where-Object { $_ })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            if (-not $segmentTokens.Contains($token)) {
                $segmentTokens.Add($token) | Out-Null
            }
        }
    }
    foreach ($hint in @(_GetHytaleSpawnerIconCategoryHints -Category $Category)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if (-not $segmentTokens.Contains($hint)) {
            $segmentTokens.Add($hint) | Out-Null
        }
    }

    foreach ($token in @($segmentTokens)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ($IconTokens -contains $token) {
            $score += 10
        }
    }

    switch ($Category) {
        'Armors' {
            if ($IconBaseName -like 'Armor_*' -or $IconBaseName -like 'Amor_*') { $score += 8 }
        }
        'Weapons' {
            if ($IconBaseName -like 'Weapon_*') { $score += 8 }
        }
        'Tools' {
            if ($IconBaseName -like 'Tool_*') { $score += 8 }
        }
        'Consumables' {
            if ($IconBaseName -like 'Food_*' -or $IconBaseName -like 'Bandage_*' -or $IconBaseName -like 'Potion_*' -or $IconBaseName -like 'Scroll*' -or $IconBaseName -like 'Recipe*') { $score += 8 }
        }
        'Back' {
            if ($IconBaseName -like '*Cape*' -or $IconBaseName -like '*Backpack*' -or $IconBaseName -like '*Quiver*') { $score += 8 }
        }
        'Torch' {
            if ($IconBaseName -like '*Torch*') { $score += 8 }
        }
    }

    if ($ItemSegments.Count -gt 0) {
        $lastSegment = [string]$ItemSegments[$ItemSegments.Count - 1]
        foreach ($token in @($lastSegment.ToLowerInvariant().Split('_') | Where-Object { $_ })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            if ($IconTokens -contains $token) { $score += 6 }
        }
    }
    if ($ItemSegments.Count -gt 1) {
        $materialSegment = [string]$ItemSegments[$ItemSegments.Count - 2]
        foreach ($token in @($materialSegment.ToLowerInvariant().Split('_') | Where-Object { $_ })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            if ($IconTokens -contains $token) { $score += 6 }
        }
    }

    return $score
}

function _SyncHytaleItemAssetCache {
    param([hashtable]$Profile = $null)

    $iconSourceDir = $null
    foreach ($root in @(_GetHytaleSpawnerIconRoots -Profile $Profile)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $candidate = Join-Path $root 'Assets\Common\Icons\ItemsGenerated'
        if (Test-Path -LiteralPath $candidate) {
            $iconSourceDir = $candidate
            break
        }
    }
    if ($null -eq $iconSourceDir) {_ImageResolutionCount optional_absent;return $null }

    $catalogItems = @(_ReadBundledHytaleSpawnerCatalogRaw)
    if ($catalogItems.Count -le 0) { return $null }

    $iconFiles = @(Get-ChildItem -LiteralPath $iconSourceDir -File -Filter '*.png' -ErrorAction SilentlyContinue)
    if ($iconFiles.Count -le 0) {_ImageResolutionCount optional_absent;return $null }

    $sourceSignature = @(
        try { (Get-Item -LiteralPath $iconSourceDir -ErrorAction Stop).FullName } catch { $iconSourceDir }
        try { (Get-Item -LiteralPath $iconSourceDir -ErrorAction Stop).LastWriteTimeUtc.Ticks } catch { '' }
        $iconFiles.Count
    ) -join '|'

    $existing = _HytaleSharedLoadItemIconManifest
    if ($existing -and [string]$existing.SourceSignature -eq $sourceSignature) {
        return $existing
    }

    $iconRows = foreach ($iconFile in @($iconFiles)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($iconFile.Name)
        [pscustomobject]@{
            BaseName = $baseName
            Path     = $iconFile.FullName
            Tokens   = @($baseName.ToLowerInvariant().Split('_') | Where-Object { $_ })
        }
    }

    $cacheDir = _HytaleSharedItemTextureDirectory
    $iconMap = @{}
    $matchedCount = 0

    foreach ($item in @($catalogItems)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $fullType = ''
        try { $fullType = [string]$item.FullType } catch { $fullType = '' }
        if ([string]::IsNullOrWhiteSpace($fullType)) { continue }

        $segments = @($fullType.Split('/') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($segments.Count -le 0) { continue }
        $category = [string]$segments[0]

        $best = $null
        $bestScore = -1
        foreach ($iconRow in @($iconRows)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $score = _GetHytaleSpawnerIconTokenScore -ItemSegments $segments -Category $category -IconTokens $iconRow.Tokens -IconBaseName $iconRow.BaseName
            if ($score -gt $bestScore) {
                $bestScore = $score
                $best = $iconRow
            }
        }

        $cacheFileName = (($fullType -replace '[\\/:*?"<>|]+', '_') + '.png')
        $cachePath = Join-Path $cacheDir $cacheFileName
        Assert-EccCachePath $cachePath

        if ($best -and $bestScore -ge 20) {
            try {
                _ImageResolutionCount copy_attempted;$imageCopyErrors=@()
                Copy-Item -LiteralPath $best.Path -Destination $cachePath -Force -ErrorVariable imageCopyErrors
                if($imageCopyErrors.Count){_ImageResolutionCount copy_failed}else{_ImageResolutionCount copy_returned}
                $iconMap[$fullType] = $cachePath
                $iconMap[[string]$item.ItemId] = $cachePath
                $matchedCount++
                continue
            } catch {_ImageResolutionCaught $_ copy_failed}
        }

        if (Test-Path -LiteralPath $cachePath) {
            _ImageResolutionCount retained_fallback
            $iconMap[$fullType] = $cachePath
            $iconMap[[string]$item.ItemId] = $cachePath
        }
    }

    $manifest = [ordered]@{
        SourceDirectory = $iconSourceDir
        SourceSignature = $sourceSignature
        UpdatedAt       = (Get-Date).ToString('o')
        MatchedCount    = $matchedCount
        ItemIconByName  = $iconMap
    }

    Write-EccCatalogCache $script:CatalogState hytale_manifest -Locate { _HytaleSharedItemIconManifestPath } -Document $manifest -Serialize {param($data) _ConvertToEccPortableCacheJson -Document $data}

    return [pscustomobject]$manifest
}

function _HytaleSharedResolveItemPreviewPath {
    param(
        [string]$ItemId,
        [string]$FullType = '',
        [object]$Manifest = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan4 = [Ecc.Diagnostics]::Begin('function:_HytaleSharedResolveItemPreviewPath', 'SpawnerCatalogs.psm1:1216', $null)
        try {
        $candidateIds = @($ItemId, $FullType) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique
    if ($candidateIds.Count -le 0) {_ImageResolutionCount optional_absent;return $null }

    if ($null -eq $Manifest) {
        $Manifest = _HytaleSharedLoadItemIconManifest
    }
    if ($Manifest -and $Manifest.ItemIconByName) {
        $map = $Manifest.ItemIconByName
        foreach ($candidateId in @($candidateIds)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            try {
                $candidate = $null
                if ($map -is [System.Collections.IDictionary]) {
                    if ($map.Contains($candidateId)) { $candidate = $map[$candidateId] }
                } else {
                    $prop = $map.PSObject.Properties[$candidateId]
                    if ($null -ne $prop) { $candidate = $prop.Value }
                }
                if (-not [string]::IsNullOrWhiteSpace([string]$candidate) -and (Test-Path -LiteralPath $candidate)) {
                    _ImageResolutionCount lookup_direct
                    return [string]$candidate
                }
            } catch {_ImageResolutionCaught $_ lookup_failed}
        }
    }

    $itemsDir = _HytaleSharedItemTextureDirectory
    foreach ($candidateId in @($candidateIds)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $fileName = (($candidateId -replace '[\\/:*?"<>|]+', '_') + '.png')
        $path = Join-Path $itemsDir $fileName
        if (Test-Path -LiteralPath $path) {
            _ImageResolutionCount lookup_fallback
            return $path
        }
    }

    _ImageResolutionCount lookup_miss
    return $null

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan4, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan4) }
    }

function _LoadBundledHytaleSpawnerCatalog {
    param([hashtable]$Profile = $null)

    $rawItems = @(_ReadBundledHytaleSpawnerCatalogRaw)
    _TraceEccCatalogDecision 'catalog-hytale-bundled' $rawItems.Count
    if ($rawItems.Count -le 0) { return @() }

    $manifest = _HytaleSharedLoadItemIconManifest
    if($manifest){_TraceEccCatalogDecision 'catalog-icon-cache-hit'}else{_TraceEccCatalogDecision 'catalog-icon-cache-unavailable'}

    $itemsWithIcons = New-Object 'System.Collections.Generic.List[object]'
    foreach ($item in @($rawItems)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $itemClone = [pscustomobject]@{}
        foreach ($prop in $item.PSObject.Properties) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            try {
                $itemClone | Add-Member -NotePropertyName $prop.Name -NotePropertyValue $prop.Value -Force
            } catch { }
        }

        $resolvedIconPath = _HytaleSharedResolveItemPreviewPath -ItemId ([string]$itemClone.ItemId) -FullType ([string]$itemClone.FullType) -Manifest $manifest
        if ($itemClone.PSObject.Properties.Name -notcontains 'IconPath') {
            $itemClone | Add-Member -NotePropertyName IconPath -NotePropertyValue $resolvedIconPath -Force
        } else {
            $itemClone.IconPath = $resolvedIconPath
        }
        $itemsWithIcons.Add($itemClone) | Out-Null
    }

    return @($itemsWithIcons.ToArray())
}

function Get-HytaleSpawnerCatalogsFromCache {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_hy
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan5 = [Ecc.Diagnostics]::Begin('function:Get-HytaleSpawnerCatalogsFromCache', 'SpawnerCatalogs.psm1:1296', $null)
        try {
        return [pscustomobject]@{
        Items    = @(_LoadBundledHytaleSpawnerCatalog -Profile $Profile)
        Vehicles = @()
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan5, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan5) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

function Get-HytaleSpawnerCatalogs {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_hy
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan6 = [Ecc.Diagnostics]::Begin('function:Get-HytaleSpawnerCatalogs', 'SpawnerCatalogs.psm1:1313', $null)
        try {
        return [pscustomobject]@{
        Items    = @(_LoadBundledHytaleSpawnerCatalog -Profile $Profile)
        Vehicles = @()
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan6, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan6) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

function _GetMinecraftSpawnerModelTextureReference {
    param(
        [System.IO.Compression.ZipArchive]$Archive,
        [hashtable]$ArchiveIndex = $null,
        [string]$ModelEntryPath
    )

    if ($null -eq $Archive -or [string]::IsNullOrWhiteSpace($ModelEntryPath)) { return $null }
    $entry = @()
    if ($ArchiveIndex) {
        $key = $ModelEntryPath.ToLowerInvariant()
        if ($ArchiveIndex.ContainsKey($key)) {
            $entry = @($ArchiveIndex[$key])
        }
    } else {
        $entry = @($Archive.Entries | Where-Object { [string]$_.FullName -ieq $ModelEntryPath } | Select-Object -First 1)
    }
    if ($entry.Count -le 0 -or -not $entry[0]) { _ImageResolutionCount optional_absent;return $null }

    $reader = $null
    $readingModel=$true
    _ImageResolutionCount json_read
    try{if($entry[0].Length -gt 4MB){_ImageResolutionCount json_oversized}}catch{} # Optional size metadata cannot alter resolution.
    try {
        $reader = New-Object System.IO.StreamReader($entry[0].Open())
        $raw = $reader.ReadToEnd()
        if ([string]::IsNullOrWhiteSpace($raw)) { _ImageResolutionCount json_empty;return $null }
        $readingModel=$false
        $json = $raw | ConvertFrom-Json -ErrorAction Stop
        _ImageResolutionCount json_ok
        if ($json.textures) {
            foreach ($textureKey in @('layer0','particle','all','top','side')) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $prop = $json.textures.PSObject.Properties[$textureKey]
                if ($null -ne $prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
                    return [string]$prop.Value
                }
            }
            foreach ($prop in $json.textures.PSObject.Properties) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                if ($prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
                    return [string]$prop.Value
                }
            }
        }
    } catch {_ImageResolutionCaught $_ $(if($readingModel){'json_unreadable'}else{'json_invalid'})}
    finally {
        if ($reader) { $reader.Dispose() }
    }

    return $null
}

function _SyncMinecraftItemAssetCache {
    param([hashtable]$Profile)

    $jarCandidates = @(_GetMinecraftSpawnerJarCandidates -Profile $Profile)
    if ($jarCandidates.Count -le 0) {
        return $null
    }

    try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue } catch { }

    $itemCacheRoot = _MinecraftSharedItemTextureDirectory
    $catalogItems = @(_ReadBundledMinecraftSpawnerCatalogRaw)
    if ($catalogItems.Count -le 0) { return $null }

    foreach ($jarCandidate in $jarCandidates) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ([string]::IsNullOrWhiteSpace([string]$jarCandidate) -or -not (Test-Path -LiteralPath $jarCandidate)) { continue }

        $jarFile = $null
        try { $jarFile = Get-Item -LiteralPath $jarCandidate -ErrorAction Stop } catch { $jarFile = $null }
        if ($null -eq $jarFile) { continue }

        $existing = _MinecraftSharedLoadItemTextureManifest
        if ($existing -and [string]$existing.SourceJar -in @($jarFile.FullName, (_GetEccSourceIdentity $jarFile.FullName)) -and [string]$existing.SourceTicks -eq [string]$jarFile.LastWriteTimeUtc.Ticks) {
            return $existing
        }

        $archive = $null
        $itemTextureByName = @{}
        try {
            $archive = [System.IO.Compression.ZipFile]::OpenRead($jarFile.FullName)
            $archiveIndex = @{}
            foreach ($entry in @($archive.Entries)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $archiveIndex[[string]$entry.FullName.ToLowerInvariant()] = $entry
            }

            $hasAssets = $archiveIndex.ContainsKey('assets/minecraft/lang/en_us.json')
            if (-not $hasAssets) {
                continue
            }

            foreach ($item in $catalogItems) {
                _ImageResolutionCount models
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $itemId = ''
                try { $itemId = [string]$item.ItemId } catch { $itemId = '' }
                if ([string]::IsNullOrWhiteSpace($itemId)) {
                    try { $itemId = ([string]$item.FullType -replace '^minecraft:', '') } catch { $itemId = '' }
                }
                if ([string]::IsNullOrWhiteSpace($itemId)) { continue }

                $textureEntryPath = "assets/minecraft/textures/item/$itemId.png"
                $textureEntry = @()
                $textureEntryKey = $textureEntryPath.ToLowerInvariant()
                if ($archiveIndex.ContainsKey($textureEntryKey)) {
                    $textureEntry = @($archiveIndex[$textureEntryKey])
                }

                if ($textureEntry.Count -le 0 -or -not $textureEntry[0]) {
                    $modelEntryPath = "assets/minecraft/models/item/$itemId.json"
                    $textureRef = _GetMinecraftSpawnerModelTextureReference -Archive $archive -ArchiveIndex $archiveIndex -ModelEntryPath $modelEntryPath
                    if (-not [string]::IsNullOrWhiteSpace($textureRef)) {
                        $normalizedTextureRef = [string]$textureRef
                        if ($normalizedTextureRef -match '^[^:]+:(.+)$') {
                            $normalizedTextureRef = $Matches[1]
                        }
                        $normalizedTextureRef = $normalizedTextureRef -replace '^#', ''
                        if (-not $normalizedTextureRef.ToLowerInvariant().EndsWith('.png')) {
                            $normalizedTextureRef = "$normalizedTextureRef.png"
                        }
                        if (-not $normalizedTextureRef.ToLowerInvariant().StartsWith('textures/')) {
                            $normalizedTextureRef = "textures/$normalizedTextureRef"
                        }
                        $resolvedEntryPath = "assets/minecraft/$normalizedTextureRef"
                        $resolvedEntryKey = $resolvedEntryPath.ToLowerInvariant()
                        if ($archiveIndex.ContainsKey($resolvedEntryKey)) {
                            $textureEntry = @($archiveIndex[$resolvedEntryKey])
                            _ImageResolutionCount model_fallback
                        } else {
                            $textureEntry = @()
                        }
                    }
                }else{_ImageResolutionCount direct}

                if ($textureEntry.Count -gt 0 -and $textureEntry[0]) {
                    $outputPath = Join-Path $itemCacheRoot ("{0}.png" -f ($itemId -replace '[^A-Za-z0-9\-_\.]+', '_'))
                    Assert-EccCachePath $outputPath
                    try {
                        _ImageResolutionCount copy_attempted
                        $sourceStream = $null
                        $targetStream = $null
                        try {
                            $sourceStream = $textureEntry[0].Open()
                            $targetStream = [System.IO.File]::Open($outputPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
                            $sourceStream.CopyTo($targetStream)
                            _ImageResolutionCount copy_returned
                        } finally {
                            if ($targetStream) { $targetStream.Dispose() }
                            if ($sourceStream) { $sourceStream.Dispose() }
                        }

                        $itemTextureByName[$itemId] = $outputPath
                        $itemTextureByName["minecraft:$itemId"] = $outputPath
                    } catch {_ImageResolutionCaught $_ copy_failed}
                }else{_ImageResolutionCount unresolved}
            }
        } catch {
            if($_.Exception.GetBaseException() -is [OperationCanceledException]){throw}
            Set-EccCacheObservation $script:CatalogState minecraft_sync read unreadable
            continue
        } finally {
            if ($archive) { $archive.Dispose() }
        }

        if ($itemTextureByName.Count -gt 0) {
            $manifest = [ordered]@{
                SourceJar         = $jarFile.FullName
                SourceTicks       = [string]$jarFile.LastWriteTimeUtc.Ticks
                UpdatedAt         = (Get-Date).ToString('o')
                ItemTextureByName = $itemTextureByName
            }

            Set-EccCacheObservation $script:CatalogState minecraft_sync read hit $itemTextureByName.Count
            Set-EccCacheObservation $script:CatalogState minecraft_sync read hit $itemTextureByName.Count
            Write-EccCatalogCache $script:CatalogState minecraft_manifest -Locate { _MinecraftSharedItemTextureManifestPath } -Document $manifest -Serialize {param($data) _ConvertToEccPortableCacheJson -Document $data}

            return [pscustomobject]$manifest
        }
    }

    return $null
}

function Get-MinecraftSpawnerCatalogsFromCache {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_mc
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan7 = [Ecc.Diagnostics]::Begin('function:Get-MinecraftSpawnerCatalogsFromCache', 'SpawnerCatalogs.psm1:1509', $null)
        try {
        return [pscustomobject]@{
        Items    = @(_LoadBundledMinecraftSpawnerCatalog -Profile $Profile)
        Vehicles = @()
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan7, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan7) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

function Get-MinecraftSpawnerCatalogs {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_mc
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan8 = [Ecc.Diagnostics]::Begin('function:Get-MinecraftSpawnerCatalogs', 'SpawnerCatalogs.psm1:1526', $null)
        try {
        return [pscustomobject]@{
        Items    = @(_LoadBundledMinecraftSpawnerCatalog -Profile $Profile)
        Vehicles = @()
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan8, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan8) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

# Catalog builders must be available to background runspaces without starting the GUI.
function _NormalizeProjectZomboidAssetKey {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $normalized = [string]$Text
    $normalized = $normalized -replace '\\', '/'
    $normalized = [System.IO.Path]::GetFileNameWithoutExtension($normalized)
    $normalized = $normalized -replace '^Item_', ''
    $normalized = $normalized -replace '^items/', ''
    $normalized = $normalized -replace '[^A-Za-z0-9]+', ''
    return $normalized.ToLowerInvariant()
}

function _GetProjectZomboidAssetCacheRoot {
    if($script:DesktopPzCache){return $script:DesktopPzCache}
    $workspaceRoot = Split-Path -Parent $PSScriptRoot
    return (Join-Path $workspaceRoot 'Config\AssetCache\ProjectZomboid')
}

function _GetProjectZomboidClientRoots {
    param([hashtable]$Profile)

    $roots = New-Object 'System.Collections.Generic.List[string]'
    $addRoot = {
        param([string]$PathValue)
        if ([string]::IsNullOrWhiteSpace($PathValue)) { return }
        $expanded = ''
        try { $expanded = [Environment]::ExpandEnvironmentVariables($PathValue) } catch { $expanded = $PathValue }
        if ([string]::IsNullOrWhiteSpace($expanded)) { return }
        if (-not (Test-Path -LiteralPath $expanded)) { return }
        $normalized = [System.IO.Path]::GetFullPath($expanded)
        if (-not $roots.Contains($normalized)) { $roots.Add($normalized) | Out-Null }
    }
    $addSteamCandidate = {
        param([string]$BasePath)

        if ([string]::IsNullOrWhiteSpace($BasePath)) { return }
        $expanded = ''
        try { $expanded = [Environment]::ExpandEnvironmentVariables($BasePath) } catch { $expanded = $BasePath }
        if ([string]::IsNullOrWhiteSpace($expanded) -or -not (Test-Path -LiteralPath $expanded)) { return }

        $normalized = ''
        try { $normalized = [System.IO.Path]::GetFullPath($expanded) } catch { $normalized = $expanded }
        if ([string]::IsNullOrWhiteSpace($normalized)) { return }

        $leaf = ''
        try { $leaf = [System.IO.Path]::GetFileName(($normalized.TrimEnd('\'))) } catch { $leaf = '' }
        if ($leaf -ieq 'ProjectZomboid') {
            & $addRoot $normalized
            return
        }

        foreach ($candidate in @(
            (Join-Path $normalized 'steamapps\common\ProjectZomboid'),
            (Join-Path $normalized 'common\ProjectZomboid'),
            (Join-Path $normalized 'ProjectZomboid')
        )) {
            & $addRoot $candidate
        }
    }
    $addSteamLibrariesFromRoot = {
        param([string]$SteamRoot)

        if ([string]::IsNullOrWhiteSpace($SteamRoot)) { return }
        & $addSteamCandidate $SteamRoot

        $libraryVdfPath = Join-Path $SteamRoot 'steamapps\libraryfolders.vdf'
        if (-not (Test-Path -LiteralPath $libraryVdfPath)) { return }

        try {
            $vdfLines = Get-Content -LiteralPath $libraryVdfPath -ErrorAction Stop
            foreach ($line in $vdfLines) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                if ($line -match '"path"\s+"([^"]+)"') {
                    $libPath = $Matches[1] -replace '\\\\', '\'
                    & $addSteamCandidate $libPath
                }
            }
        } catch { }
    }

    try { & $addRoot ([string]$Profile.FolderPath) } catch { }
    try {
        if ($script:SharedState -and $script:SharedState.Settings) {
            & $addRoot ([string]$script:SharedState.Settings.ProjectZomboidClientPath)
        }
    } catch { }
    try {
        $profileRoot = [string]$Profile.FolderPath
        if (-not [string]::IsNullOrWhiteSpace($profileRoot) -and (Test-Path -LiteralPath $profileRoot)) {
            $profileFull = [System.IO.Path]::GetFullPath($profileRoot)
            $commonDir = Split-Path -Parent $profileFull
            if (-not [string]::IsNullOrWhiteSpace($commonDir)) {
                & $addSteamCandidate (Join-Path $commonDir 'ProjectZomboid')
            }
        }
    } catch { }
    foreach ($steamRoot in @(
        (try { (Get-ItemProperty -Path 'HKCU:\Software\Valve\Steam' -Name 'SteamPath' -ErrorAction Stop).SteamPath } catch { $null }),
        (try { (Get-ItemProperty -Path 'HKLM:\SOFTWARE\WOW6432Node\Valve\Steam' -Name 'InstallPath' -ErrorAction Stop).InstallPath } catch { $null }),
        (Join-Path ${env:ProgramFiles(x86)} 'Steam'),
        (Join-Path $env:ProgramFiles 'Steam')
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
        & $addSteamLibrariesFromRoot $steamRoot
    }
    try {
        foreach ($drive in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            if (-not $drive.Root) { continue }
            foreach ($basePath in @(
                (Join-Path $drive.Root 'SteamLibrary'),
                (Join-Path $drive.Root 'Program Files (x86)\Steam'),
                (Join-Path $drive.Root 'Program Files\Steam')
            )) {
                & $addSteamLibrariesFromRoot $basePath
            }
        }
    } catch { }

    return @($roots)
}

function _LoadProjectZomboidAssetCacheManifest {
    $cacheRoot = _GetProjectZomboidAssetCacheRoot
    $direct=_ReadImageResolutionManifest (Join-Path $cacheRoot 'item-texture-manifest.json') pz_manifest ItemTextureByName
    if($direct){return $direct}
    $importRoot=Join-Path $cacheRoot 'ImportedClient'
    $importManifest=_ReadImageResolutionManifest (Join-Path $importRoot 'import-manifest.json') pz_import
    if(!$importManifest){return $null}
    try {
        $itemFolder = [string]$importManifest.itemFolder
        $metadataFolder = [string]$importManifest.metadataFolder
        $itemXmlPath = if (-not [string]::IsNullOrWhiteSpace($metadataFolder)) { Join-Path $metadataFolder 'items.xml' } else { '' }
        if ([string]::IsNullOrWhiteSpace($itemFolder) -or -not (Test-Path -LiteralPath $itemFolder)) { return $null }

        $fileByExactKey = @{}
        $fileByNormalizedKey = @{}
        foreach ($file in @(Get-ChildItem -LiteralPath $itemFolder -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $fullPath = $file.FullName
            $leafName = $file.BaseName
            foreach ($key in @($leafName.ToLowerInvariant(), (_NormalizeProjectZomboidAssetKey $leafName)) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                if (-not $fileByExactKey.ContainsKey($key)) { $fileByExactKey[$key] = $fullPath }
                if (-not $fileByNormalizedKey.ContainsKey($key)) { $fileByNormalizedKey[$key] = $fullPath }
            }
        }

        $map = @{}
        if (-not [string]::IsNullOrWhiteSpace($itemXmlPath) -and (Test-Path -LiteralPath $itemXmlPath)) {
            [xml]$itemXml = Get-Content -LiteralPath $itemXmlPath -ErrorAction Stop
            foreach ($node in @($itemXml.itemManager.m_Items)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $textureRef = [string]$node.m_Texture
                $modelRef = [string]$node.m_Model
                if ([string]::IsNullOrWhiteSpace($textureRef)) { continue }

                $resolvedPath = $null
                foreach ($key in @(
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_NormalizeProjectZomboidAssetKey $textureRef)
                ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
                    if ($fileByExactKey.ContainsKey($key)) { $resolvedPath = $fileByExactKey[$key]; break }
                    if ($fileByNormalizedKey.ContainsKey($key)) { $resolvedPath = $fileByNormalizedKey[$key]; break }
                }
                if (-not $resolvedPath) { continue }

                $itemKeys = @(
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_NormalizeProjectZomboidAssetKey $textureRef)
                )
                if (-not [string]::IsNullOrWhiteSpace($modelRef)) {
                    $itemKeys += ([System.IO.Path]::GetFileName($modelRef)).ToLowerInvariant()
                    $itemKeys += (_NormalizeProjectZomboidAssetKey $modelRef)
                }

                foreach ($key in ($itemKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if (-not $map.ContainsKey($key)) {
                        $map[$key] = $resolvedPath
                    }
                }
            }
        }

        _ImageResolutionCount manifest_valid
        return [pscustomobject]@{
            SourceRoot = if ($importManifest.PSObject.Properties.Name -contains 'sourceRoot') { [string]$importManifest.sourceRoot } else { $importRoot }
            SourceTicks = if ($importManifest.PSObject.Properties.Name -contains 'importedAt') { [string]$importManifest.importedAt } else { '' }
            UpdatedAt = if ($importManifest.PSObject.Properties.Name -contains 'importedAt') { [string]$importManifest.importedAt } else { (Get-Date).ToString('o') }
            ItemTextureByName = $map
        }
    } catch {
        if($_.Exception.GetBaseException() -is [OperationCanceledException]){throw}
        _ImageResolutionCaught $_ manifest_unreadable
        return $null
    }
}

function _GetProjectZomboidCatalogCacheDirectory {
    Join-Path (_GetProjectZomboidAssetCacheRoot) 'Catalogs'
}

function _GetProjectZomboidCatalogCachePath {
    param(
        [string]$CatalogName,
        [string]$CacheKey
    )

    $safeName = if ([string]::IsNullOrWhiteSpace($CatalogName)) { 'catalog' } else { $CatalogName }
    $safeKey = _PzPortableCatalogKey $CacheKey
    return (Join-Path (_GetProjectZomboidCatalogCacheDirectory) "$safeName-$safeKey.json")
}

function _LoadProjectZomboidCatalogCache {
    param([string]$CatalogName,[string]$CacheKey)
    $role=if($CatalogName -eq 'pz-vehicle-catalog'){'pz_vehicle'}else{'pz_item'}
    Read-EccCatalogCache $script:CatalogState $role -Arguments @($CatalogName,$CacheKey) -Shape pz -Locate {
        param($name,$key) _GetProjectZomboidCatalogCachePath $name $key
    } -Resolve {param($data) _ResolveEccCachedAssetReferences -Document $data}
}

function _SaveProjectZomboidCatalogCache {
    param([string]$CatalogName,[string]$CacheKey,[object[]]$Entries,$Receipt)
    $role=if($CatalogName -eq 'pz-vehicle-catalog'){'pz_vehicle'}else{'pz_item'}
    Write-EccCatalogCache $script:CatalogState $role -Arguments @($CatalogName,$CacheKey) -Document $Entries -Receipt $Receipt -Locate {
        param($name,$key) _GetProjectZomboidCatalogCachePath $name $key
    } -Serialize {param($data) _ConvertToEccPortableCacheJson -Document $data}
}

function _NewProjectZomboidCatalogScanCompleteness {
    param(
        [ValidateSet('Item','Vehicle')][string]$Kind,
        [string]$Source = 'installed'
    )

    # This is intentionally aggregate-only.  It lets callers distinguish a
    # usable partial source scan from a verified complete one without retaining
    # source paths, file names, or script content.
    return [pscustomobject][ordered]@{
        Kind                  = $Kind
        Source                = $Source
        ScanOutcome           = 'unknown'
        DiscoveryOutcome      = 'unknown'
        ReadOutcome           = 'unknown'
        CatalogCache          = 'not_used'
        CachePublication      = 'not_attempted'
        ParserCoverage        = 'recognized_definitions_only'
        FilesDiscovered       = $null
        FilesRead             = $null
        FilesUnreadable       = $null
        DefinitionsAccepted   = $null
        DefinitionsExcluded   = $null
        DefinitionsUnfinished = $null
    }
}

function _RememberProjectZomboidCatalogScanCompleteness {
    param(
        [ValidateSet('Item','Vehicle')][string]$Kind,
        [string]$CacheKey,
        [object]$Completeness
    )

    if ($null -eq $script:ProjectZomboidCatalogScanCompleteness) {
        $script:ProjectZomboidCatalogScanCompleteness = @{}
    }
    # The catalog owners retain one current item and one current vehicle cache.
    # Keep matching scalar provenance only; never accumulate historical source
    # roots/cache keys in this module-level state.
    $identity = ''
    if ($CacheKey) {
        $hash = [Security.Cryptography.SHA256]::Create()
        try { $identity = [Convert]::ToBase64String($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($CacheKey))) }
        finally { $hash.Dispose() }
    }
    $script:ProjectZomboidCatalogScanCompleteness["Last$Kind"] = @{ Identity=$identity; Summary=$Completeness }
}

function _GetProjectZomboidCatalogScanCompleteness {
    param(
        [ValidateSet('Item','Vehicle')][string]$Kind,
        [string]$CacheKey
    )

    if ($null -eq $script:ProjectZomboidCatalogScanCompleteness) { return $null }
    $key = "Last$Kind"
    $saved = $script:ProjectZomboidCatalogScanCompleteness[$key]
    if ($null -eq $saved) { return $null }
    if ($CacheKey) {
        $hash = [Security.Cryptography.SHA256]::Create()
        try { $identity = [Convert]::ToBase64String($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($CacheKey))) }
        finally { $hash.Dispose() }
        if ($identity -ne $saved.Identity) { return $null }
    }

    $copy = [ordered]@{}
    foreach ($property in $saved.Summary.PSObject.Properties) { $copy[$property.Name] = $property.Value }
    return [pscustomobject]$copy
}

function _GetProjectZomboidCatalogCompletenessEnvelope {
    param(
        [ValidateSet('Item','Vehicle')][string]$Kind,
        [string]$Source,
        [bool]$FallbackUsed = $false,
        [int]$RowCount = -1
    )

    $scan = $null
    # Only a call that actually used the installed reader may reuse its most
    # recent aggregate state.  Cache-only responses deliberately stay unknown:
    # an earlier in-memory scan cannot prove the contents of a disk cache.
    if ($Source -in @('installed','bundled_fallback')) {
        $scan = _GetProjectZomboidCatalogScanCompleteness -Kind $Kind
    }
    if ($null -eq $scan -and $Source -ne 'bundled') {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind $Kind -Source $Source
    }
    $effectiveSource = $Source
    if ($Source -eq 'installed' -and $scan -and $scan.Source -eq 'installed_cache') {
        $effectiveSource = 'installed_cache'
    }
    return [pscustomobject][ordered]@{
        Source       = $effectiveSource
        Availability = if ($RowCount -lt 0) { 'unknown' } elseif ($RowCount -eq 0) { 'unavailable' } else { 'available' }
        RowsReturned = if ($RowCount -lt 0) { $null } else { $RowCount }
        FallbackAttempted = $FallbackUsed
        FallbackUsed = ($FallbackUsed -and $RowCount -gt 0)
        Scan         = $scan
    }
}

function _GetProjectZomboidAssetIndex {
    param([string]$GameRoot)

    if ([string]::IsNullOrWhiteSpace($GameRoot) -or -not (Test-Path -LiteralPath $GameRoot)) { return $null }
    if ($null -eq $script:ProjectZomboidAssetIndexCache) {
        $script:ProjectZomboidAssetIndexCache = @{}
    }

    $itemXmlPath = Join-Path $GameRoot 'media\items\items.xml'
    $latestTicks = 0L
    try {
        $candidateFiles = @()
        if (Test-Path -LiteralPath $itemXmlPath) {
            $candidateFiles += Get-Item -LiteralPath $itemXmlPath -ErrorAction SilentlyContinue
        }
        foreach ($dir in @(
            (Join-Path $GameRoot 'media\textures'),
            (Join-Path $GameRoot 'media\inventory')
        )) {
            if (-not (Test-Path -LiteralPath $dir)) { continue }
            $latest = Get-ChildItem -LiteralPath $dir -Recurse -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') } |
                Sort-Object LastWriteTimeUtc -Descending |
                Select-Object -First 1
            if ($latest) { $candidateFiles += $latest }
        }
        if ($candidateFiles.Count -gt 0) {
            $latestTicks = ($candidateFiles | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1).LastWriteTimeUtc.Ticks
        }
    } catch { }

    $cacheKey = "$GameRoot|assets|$latestTicks"
    if ($script:ProjectZomboidAssetIndexCache.ContainsKey($cacheKey)) {
        return $script:ProjectZomboidAssetIndexCache[$cacheKey]
    }

    $index = [ordered]@{
        ByExactPathKey    = @{}
        ByFileNameKey     = @{}
        ByNormalizedKey   = @{}
        ItemTextureByName = @{}
    }

    $assetRoots = @(
        (Join-Path $GameRoot 'media\textures'),
        (Join-Path $GameRoot 'media\inventory'),
        (Join-Path $GameRoot 'media\ui'),
        (Join-Path $GameRoot 'media\ui\ItemIcons')
    ) | Where-Object { Test-Path -LiteralPath $_ }

    foreach ($dir in $assetRoots) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        foreach ($file in @(Get-ChildItem -LiteralPath $dir -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') })) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $fullPath = $file.FullName
            $leafName = $file.BaseName
            $relativePath = $fullPath.Substring($GameRoot.Length).TrimStart('\').Replace('\','/')
            $exactKeys = @(
                $relativePath.ToLowerInvariant(),
                $leafName.ToLowerInvariant()
            ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
            foreach ($key in $exactKeys) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                if (-not $index.ByExactPathKey.ContainsKey($key)) { $index.ByExactPathKey[$key] = $fullPath }
                if (-not $index.ByFileNameKey.ContainsKey($key)) { $index.ByFileNameKey[$key] = $fullPath }
            }

            $normalizedKeys = @(
                (_NormalizeProjectZomboidAssetKey $relativePath),
                (_NormalizeProjectZomboidAssetKey $leafName)
            ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique
            foreach ($key in $normalizedKeys) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                if (-not $index.ByNormalizedKey.ContainsKey($key)) { $index.ByNormalizedKey[$key] = $fullPath }
            }
        }
    }

    if (Test-Path -LiteralPath $itemXmlPath) {
        try {
            [xml]$itemXml = Get-Content -LiteralPath $itemXmlPath -ErrorAction Stop
            foreach ($node in @($itemXml.itemManager.m_Items)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                $textureRef = [string]$node.m_Texture
                $modelRef = [string]$node.m_Model
                if ([string]::IsNullOrWhiteSpace($textureRef)) { continue }

                $resolvedPath = $null
                $candidateKeys = @(
                    $textureRef.ToLowerInvariant(),
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_NormalizeProjectZomboidAssetKey $textureRef)
                ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique

                foreach ($key in $candidateKeys) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if ($index.ByExactPathKey.ContainsKey($key)) { $resolvedPath = $index.ByExactPathKey[$key]; break }
                    if ($index.ByFileNameKey.ContainsKey($key))  { $resolvedPath = $index.ByFileNameKey[$key]; break }
                    if ($index.ByNormalizedKey.ContainsKey($key)) { $resolvedPath = $index.ByNormalizedKey[$key]; break }
                }
                if (-not $resolvedPath) { continue }

                $itemKeys = @(
                    ([System.IO.Path]::GetFileName($textureRef)).ToLowerInvariant(),
                    (_NormalizeProjectZomboidAssetKey $textureRef)
                )
                if (-not [string]::IsNullOrWhiteSpace($modelRef)) {
                    $itemKeys += ([System.IO.Path]::GetFileName($modelRef)).ToLowerInvariant()
                    $itemKeys += (_NormalizeProjectZomboidAssetKey $modelRef)
                }

                foreach ($key in ($itemKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                    if (-not $index.ItemTextureByName.ContainsKey($key)) {
                        $index.ItemTextureByName[$key] = $resolvedPath
                    }
                }
            }
        } catch { }
    }

    $script:ProjectZomboidAssetIndexCache.Clear()
    $script:ProjectZomboidAssetIndexCache[$cacheKey] = [pscustomobject]$index
    return $script:ProjectZomboidAssetIndexCache[$cacheKey]
}

function _SyncProjectZomboidItemAssetCache {
    param([hashtable]$Profile)

    $clientRoot = $null
    foreach ($root in @(_GetProjectZomboidClientRoots -Profile $Profile)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if (-not [string]::IsNullOrWhiteSpace($root) -and (Test-Path -LiteralPath (Join-Path $root 'media\items\items.xml'))) {
            $clientRoot = $root
            break
        }
    }
    if ([string]::IsNullOrWhiteSpace($clientRoot)) { return $null }

    $assetIndex = _GetProjectZomboidAssetIndex -GameRoot $clientRoot
    if ($null -eq $assetIndex -or $assetIndex.ItemTextureByName.Count -eq 0) { return $null }

    $cacheRoot = _GetProjectZomboidAssetCacheRoot
    $itemsCacheRoot = Join-Path $cacheRoot 'Items'
    $manifestPath = Join-Path $cacheRoot 'item-texture-manifest.json'

    $latestTicks = 0L
    try {
        $itemXml = Get-Item -LiteralPath (Join-Path $clientRoot 'media\items\items.xml') -ErrorAction SilentlyContinue
        $latestTexture = Get-ChildItem -LiteralPath (Join-Path $clientRoot 'media\textures') -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -in @('.png', '.jpg', '.jpeg') } |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 1
        $candidates = @($itemXml, $latestTexture) | Where-Object { $null -ne $_ }
        if ($candidates.Count -gt 0) {
            $latestTicks = ($candidates | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1).LastWriteTimeUtc.Ticks
        }
    } catch { }

    try {
        $existing = _LoadProjectZomboidAssetCacheManifest
        if ($existing -and [string]$existing.SourceRoot -in @($clientRoot, (_GetEccSourceIdentity $clientRoot)) -and [string]$existing.SourceTicks -eq [string]$latestTicks) {
            return $existing
        }
    } catch { }

    Assert-EccCachePath $itemsCacheRoot
    [void][IO.Directory]::CreateDirectory($itemsCacheRoot)

    $manifestMap = @{}
    $copiedTargets = @{}
    foreach ($entry in $assetIndex.ItemTextureByName.GetEnumerator()) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $key = [string]$entry.Key
        $sourcePath = [string]$entry.Value
        if ([string]::IsNullOrWhiteSpace($key) -or [string]::IsNullOrWhiteSpace($sourcePath)) { continue }
        if (-not (Test-Path -LiteralPath $sourcePath)) { continue }

        $relativePath = ''
        try {
            $relativePath = $sourcePath.Substring($clientRoot.Length).TrimStart('\')
        } catch {
            $relativePath = Split-Path -Leaf $sourcePath
        }
        if ([string]::IsNullOrWhiteSpace($relativePath)) {
            $relativePath = Split-Path -Leaf $sourcePath
        }
        $targetPath = Join-Path $itemsCacheRoot $relativePath
        Assert-EccCachePath $targetPath
        $targetDir = Split-Path -Parent $targetPath
        if (-not (Test-Path -LiteralPath $targetDir)) {
            [void][IO.Directory]::CreateDirectory($targetDir)
        }

        if (-not $copiedTargets.ContainsKey($targetPath)) {
            _ImageResolutionCount copy_attempted;$imageCopyErrors=@()
            try{Copy-Item -LiteralPath $sourcePath -Destination $targetPath -Force -ErrorVariable imageCopyErrors}catch{_ImageResolutionCaught $_ copy_failed;throw}
            if($imageCopyErrors.Count){_ImageResolutionCount copy_failed}else{_ImageResolutionCount copy_returned}
            $copiedTargets[$targetPath] = $true
        }
        $manifestMap[$key] = $targetPath
    }

    $manifest = [ordered]@{
        SourceRoot = $clientRoot
        SourceTicks = "$latestTicks"
        UpdatedAt = (Get-Date).ToString('o')
        ItemTextureByName = $manifestMap
    }
    Write-EccCatalogCache $script:CatalogState pz_manifest -Locate {param($file) $file} -Arguments @($manifestPath) -Document $manifest -Serialize {param($data) _ConvertToEccPortableCacheJson -Document $data}

    return [pscustomobject]$manifest
}

function _ResolveProjectZomboidItemPreviewPath {
    param(
        [hashtable]$Profile,
        [string]$ItemName,
        [string]$IconName,
        [object]$CacheManifest = $null
    )

    $candidateKeys = New-Object 'System.Collections.Generic.List[string]'
    foreach ($value in @($IconName, $ItemName)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        if ([string]::IsNullOrWhiteSpace($value)) { continue }
        $candidateKeys.Add(([string]$value).ToLowerInvariant()) | Out-Null
        $candidateKeys.Add((_NormalizeProjectZomboidAssetKey $value)) | Out-Null
        $candidateKeys.Add(("items/{0}" -f [string]$value).ToLowerInvariant()) | Out-Null
        $candidateKeys.Add((_NormalizeProjectZomboidAssetKey ("items/{0}" -f [string]$value))) | Out-Null
        $candidateKeys.Add(("Item_{0}" -f [string]$value).ToLowerInvariant()) | Out-Null
        $candidateKeys.Add((_NormalizeProjectZomboidAssetKey ("Item_{0}" -f [string]$value))) | Out-Null
    }

    if ($null -eq $CacheManifest) {
        $CacheManifest = _LoadProjectZomboidAssetCacheManifest
    }
    if ($null -eq $CacheManifest) {
        $CacheManifest = _SyncProjectZomboidItemAssetCache -Profile $Profile
    }

    foreach ($key in @($candidateKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        try {
            if ($CacheManifest -and $CacheManifest.ItemTextureByName -and $CacheManifest.ItemTextureByName.PSObject.Properties.Name -contains $key) {
                $cachedPath = [string]$CacheManifest.ItemTextureByName.$key
                if (-not [string]::IsNullOrWhiteSpace($cachedPath) -and (Test-Path -LiteralPath $cachedPath)) {
                    _ImageResolutionCount lookup_direct
                    return $cachedPath
                }
            }
        } catch {_ImageResolutionCaught $_ lookup_failed}
    }

    $fallbackRoots = @(_GetProjectZomboidClientRoots -Profile $Profile)
    foreach ($root in $fallbackRoots) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $assetIndex = _GetProjectZomboidAssetIndex -GameRoot $root
        if ($null -eq $assetIndex) { continue }
        foreach ($key in @($candidateKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            if ($assetIndex.ItemTextureByName.ContainsKey($key)) {_ImageResolutionCount lookup_fallback;return $assetIndex.ItemTextureByName[$key] }
            if ($assetIndex.ByExactPathKey.ContainsKey($key))    {_ImageResolutionCount lookup_fallback;return $assetIndex.ByExactPathKey[$key] }
            if ($assetIndex.ByFileNameKey.ContainsKey($key))     {_ImageResolutionCount lookup_fallback;return $assetIndex.ByFileNameKey[$key] }
            if ($assetIndex.ByNormalizedKey.ContainsKey($key))   {_ImageResolutionCount lookup_fallback;return $assetIndex.ByNormalizedKey[$key] }
        }
    }

    _ImageResolutionCount lookup_miss
    return $null
}

function _GetProjectZomboidItemCatalog {
    param([hashtable]$Profile)

    $gameRoot = ''
    try { $gameRoot = [string]$Profile.FolderPath } catch { $gameRoot = '' }
    if ([string]::IsNullOrWhiteSpace($gameRoot) -or -not (Test-Path -LiteralPath $gameRoot)) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Item
        $scan.ScanOutcome = 'unavailable'
        $scan.DiscoveryOutcome = 'not_started'
        $scan.ReadOutcome = 'not_started'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Item -Completeness $scan
        return @()
    }

    $scriptsDir = Join-Path $gameRoot 'media\scripts\generated\items'
    if (-not (Test-Path -LiteralPath $scriptsDir)) {
        $scriptsDir = Join-Path $gameRoot 'media\scripts\items'
    }
    if (-not (Test-Path -LiteralPath $scriptsDir)) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Item
        $scan.ScanOutcome = 'unavailable'
        $scan.DiscoveryOutcome = 'not_started'
        $scan.ReadOutcome = 'not_started'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Item -Completeness $scan
        return @()
    }

    if ($null -eq $script:ProjectZomboidItemCatalogCache) {
        $script:ProjectZomboidItemCatalogCache = @{}
    }

    $latestTicks = 0L
    if($script:DesktopPzCache){$latestTicks=_DesktopPzScriptSignature $scriptsDir}
    else {try {
        $latestFile = Get-ChildItem -LiteralPath $scriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 1
        if ($latestFile) { $latestTicks = $latestFile.LastWriteTimeUtc.Ticks }
    } catch { }}

    # The desktop worker resolves thumbnails for visible rows after paging.
    $assetManifest = if($script:DesktopPzCache){[pscustomobject]@{SourceTicks='desktop'}}else{_LoadProjectZomboidAssetCacheManifest}
    if ($null -eq $assetManifest) {
        $assetManifest = _SyncProjectZomboidItemAssetCache -Profile $Profile
    }
    $assetSignature = ''
    try {
        if ($assetManifest) {
            $assetSignature = if ($assetManifest.PSObject.Properties.Name -contains 'SourceTicks') { [string]$assetManifest.SourceTicks } else { '' }
            if ([string]::IsNullOrWhiteSpace($assetSignature) -and $assetManifest.PSObject.Properties.Name -contains 'UpdatedAt') {
                $assetSignature = [string]$assetManifest.UpdatedAt
            }
        }
    } catch { $assetSignature = '' }

    $cacheKey = "$gameRoot|$latestTicks|$assetSignature"
    if ($script:ProjectZomboidItemCatalogCache.ContainsKey($cacheKey)) {
        $scan = _GetProjectZomboidCatalogScanCompleteness -Kind Item -CacheKey $cacheKey
        if ($null -eq $scan) {
            $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Item -Source 'installed_cache'
        }
        $scan.CatalogCache = 'memory'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Item -CacheKey $cacheKey -Completeness $scan
        return @($script:ProjectZomboidItemCatalogCache[$cacheKey])
    }

    $diskCachedCatalog = @(_LoadProjectZomboidCatalogCache -CatalogName 'pz-item-catalog' -CacheKey $cacheKey)
    if ($diskCachedCatalog -and $diskCachedCatalog.Count -gt 0) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Item -Source 'installed_cache'
        $scan.CatalogCache = 'disk'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Item -CacheKey $cacheKey -Completeness $scan
        $script:ProjectZomboidItemCatalogCache.Clear()
        $script:ProjectZomboidItemCatalogCache[$cacheKey] = @($diskCachedCatalog)
        return @($diskCachedCatalog)
    }

    $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Item
    $results = New-Object System.Collections.Generic.List[object]
    $discoveredFiles = New-Object System.Collections.Generic.List[object]
    $discoveryErrors = @()
    try {
        Get-ChildItem -LiteralPath $scriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue -ErrorVariable discoveryErrors |
            ForEach-Object { $discoveredFiles.Add($_) }
    } catch {
        $discoveryErrors += $_
    }
    $files = @($discoveredFiles.ToArray())
    $scan.FilesDiscovered = $files.Count
    $scan.DiscoveryOutcome = if ($discoveryErrors.Count) { 'partial' } else { 'complete' }
    $scan.FilesRead = 0
    $scan.FilesUnreadable = 0
    $scan.DefinitionsAccepted = 0
    $scan.DefinitionsExcluded = 0
    $scan.DefinitionsUnfinished = 0

    foreach ($file in $files) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $moduleName = 'Base'
        $inItem = $false
        $itemName = ''
        $props = @{}

        try {
            $rawLines = @(Get-Content -LiteralPath $file.FullName -ErrorAction Stop)
            $scan.FilesRead++
        } catch {
            $scan.FilesUnreadable++
            continue
        }
        foreach ($rawLine in $rawLines) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $line = ($rawLine -replace '//.*$', '').Trim()
            if ([string]::IsNullOrWhiteSpace($line)) { continue }

            if (-not $inItem) {
                if ($line -match '^module\s+([A-Za-z0-9_]+)\s*$') {
                    $moduleName = $Matches[1]
                    continue
                }
                if ($line -match '^item\s+([A-Za-z0-9_]+)\s*$') {
                    $inItem = $true
                    $itemName = $Matches[1]
                    $props = @{}
                }
                continue
            }

            if ($line -eq '{') { continue }
            if ($line -eq '}') {
                $isObsolete = $false
                $isHidden = $false
                if ($props.ContainsKey('OBSOLETE')) { $isObsolete = ($props['OBSOLETE'] -match '^(?i:true|yes|1)$') }
                if ($props.ContainsKey('Hidden'))   { $isHidden   = ($props['Hidden']   -match '^(?i:true|yes|1)$') }

                if ($isObsolete -or $isHidden) {
                    $scan.DefinitionsExcluded++
                } elseif (-not [string]::IsNullOrWhiteSpace($itemName)) {
                    $displayName = if ($props.ContainsKey('DisplayName') -and -not [string]::IsNullOrWhiteSpace($props['DisplayName'])) {
                        [string]$props['DisplayName']
                    } else {
                        $itemName
                    }
                    $iconName = if ($props.ContainsKey('Icon')) { [string]$props['Icon'] } else { '' }

                    $results.Add([pscustomobject]@{
                        FullType        = "$moduleName.$itemName"
                        DisplayName     = $displayName
                        ListText        = "$displayName [$moduleName.$itemName]"
                        Module          = $moduleName
                        ItemName        = $itemName
                        DisplayCategory = if ($props.ContainsKey('DisplayCategory')) { [string]$props['DisplayCategory'] } else { '' }
                        ItemType        = if ($props.ContainsKey('ItemType')) { [string]$props['ItemType'] } else { '' }
                        IconName        = $iconName
                        IconPath        = if($script:DesktopPzCache){''}else{_ResolveProjectZomboidItemPreviewPath -Profile $Profile -ItemName $itemName -IconName $iconName -CacheManifest $assetManifest}
                    }) | Out-Null
                    $scan.DefinitionsAccepted++
                }

                $inItem = $false
                $itemName = ''
                $props = @{}
                continue
            }

            if ($line -match '^([A-Za-z0-9_]+)\s*=\s*(.+?)(?:,)?$') {
                $props[$Matches[1]] = $Matches[2].Trim()
            }
        }
        if ($inItem) { $scan.DefinitionsUnfinished++ }
    }

    if ($scan.ScanOutcome -ne 'unavailable') {
        $scan.ReadOutcome = if ($scan.FilesUnreadable -gt 0) { 'partial' } else { 'complete' }
        $scan.ScanOutcome = if ($scan.DiscoveryOutcome -ne 'complete' -or $scan.FilesUnreadable -gt 0 -or $scan.DefinitionsUnfinished -gt 0) { 'partial' } else { 'no_detected_gaps' }
    }

    $catalog = @(
        $results |
        Sort-Object @{ Expression = { if ([string]::IsNullOrWhiteSpace($_.DisplayCategory)) { 'zzz_misc' } else { $_.DisplayCategory } } }, DisplayName, FullType -Unique
    )
    $script:ProjectZomboidItemCatalogCache.Clear()
    # Keep useful partial rows for this response, but allow a later retry.
    if($script:DesktopPzCache -and $latestTicks -ne (_DesktopPzScriptSignature $scriptsDir)){throw 'Item scripts changed during the scan.'}
    if ($scan.ScanOutcome -eq 'no_detected_gaps') {
        _SaveProjectZomboidCatalogCache -CatalogName 'pz-item-catalog' -CacheKey $cacheKey -Entries $catalog -Receipt $scan
        $script:ProjectZomboidItemCatalogCache[$cacheKey] = $catalog
    }
    _RememberProjectZomboidCatalogScanCompleteness -Kind Item -CacheKey $cacheKey -Completeness $scan
    return $catalog
}

function _FormatProjectZomboidDisplayName {
    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) { return '' }

    $formatted = $Name -replace '_', ' '
    $formatted = $formatted -creplace '([a-z0-9])([A-Z])', '$1 $2'
    $formatted = $formatted -replace '\s+', ' '
    return $formatted.Trim()
}

function _GetProjectZomboidVehicleCatalog {
    param([hashtable]$Profile)

    $gameRoot = ''
    try { $gameRoot = [string]$Profile.FolderPath } catch { $gameRoot = '' }
    if ([string]::IsNullOrWhiteSpace($gameRoot) -or -not (Test-Path -LiteralPath $gameRoot)) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Vehicle
        $scan.ScanOutcome = 'unavailable'
        $scan.DiscoveryOutcome = 'not_started'
        $scan.ReadOutcome = 'not_started'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Vehicle -Completeness $scan
        return @()
    }

    $scriptsDir = Join-Path $gameRoot 'media\scripts\generated\vehicles'
    if (-not (Test-Path -LiteralPath $scriptsDir)) {
        $scriptsDir = Join-Path $gameRoot 'media\scripts\vehicles'
    }
    if (-not (Test-Path -LiteralPath $scriptsDir)) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Vehicle
        $scan.ScanOutcome = 'unavailable'
        $scan.DiscoveryOutcome = 'not_started'
        $scan.ReadOutcome = 'not_started'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Vehicle -Completeness $scan
        return @()
    }

    if ($null -eq $script:ProjectZomboidVehicleCatalogCache) {
        $script:ProjectZomboidVehicleCatalogCache = @{}
    }

    $latestTicks = 0L
    if($script:DesktopPzCache){$latestTicks=_DesktopPzScriptSignature $scriptsDir}
    else {try {
        $latestFile = Get-ChildItem -LiteralPath $scriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 1
        if ($latestFile) { $latestTicks = $latestFile.LastWriteTimeUtc.Ticks }
    } catch { }}

    $cacheKey = "$gameRoot|vehicles|$latestTicks"
    if ($script:ProjectZomboidVehicleCatalogCache.ContainsKey($cacheKey)) {
        $scan = _GetProjectZomboidCatalogScanCompleteness -Kind Vehicle -CacheKey $cacheKey
        if ($null -eq $scan) {
            $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Vehicle -Source 'installed_cache'
        }
        $scan.CatalogCache = 'memory'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Vehicle -CacheKey $cacheKey -Completeness $scan
        return @($script:ProjectZomboidVehicleCatalogCache[$cacheKey])
    }

    $diskCachedCatalog = @(_LoadProjectZomboidCatalogCache -CatalogName 'pz-vehicle-catalog' -CacheKey $cacheKey)
    if ($diskCachedCatalog -and $diskCachedCatalog.Count -gt 0) {
        $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Vehicle -Source 'installed_cache'
        $scan.CatalogCache = 'disk'
        _RememberProjectZomboidCatalogScanCompleteness -Kind Vehicle -CacheKey $cacheKey -Completeness $scan
        $script:ProjectZomboidVehicleCatalogCache.Clear()
        $script:ProjectZomboidVehicleCatalogCache[$cacheKey] = @($diskCachedCatalog)
        return @($diskCachedCatalog)
    }

    $scan = _NewProjectZomboidCatalogScanCompleteness -Kind Vehicle
    $results = New-Object System.Collections.Generic.List[object]
    $discoveredFiles = New-Object System.Collections.Generic.List[object]
    $discoveryErrors = @()
    try {
        Get-ChildItem -LiteralPath $scriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue -ErrorVariable discoveryErrors |
            ForEach-Object { $discoveredFiles.Add($_) }
    } catch {
        $discoveryErrors += $_
    }
    $files = @($discoveredFiles.ToArray())
    $scan.FilesDiscovered = $files.Count
    $scan.DiscoveryOutcome = if ($discoveryErrors.Count) { 'partial' } else { 'complete' }
    $scan.FilesRead = 0
    $scan.FilesUnreadable = 0
    $scan.DefinitionsAccepted = 0
    $scan.DefinitionsExcluded = 0
    $scan.DefinitionsUnfinished = 0

    foreach ($file in $files) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
        $moduleName = 'Base'
        $inVehicle = $false
        $braceDepth = 0
        $vehicleName = ''
        $props = @{}

        try {
            $rawLines = @(Get-Content -LiteralPath $file.FullName -ErrorAction Stop)
            $scan.FilesRead++
        } catch {
            $scan.FilesUnreadable++
            continue
        }
        foreach ($rawLine in $rawLines) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
            $line = ($rawLine -replace '//.*$', '').Trim()
            if ([string]::IsNullOrWhiteSpace($line)) { continue }

            if (-not $inVehicle) {
                if ($line -match '^template\s+vehicle\s+[A-Za-z0-9_]+\s*$') {
                    $scan.DefinitionsExcluded++
                    continue
                }
                if ($line -match '^module\s+([A-Za-z0-9_]+)\s*$') {
                    $moduleName = $Matches[1]
                    continue
                }
                if ($line -match '^vehicle\s+([A-Za-z0-9_]+)\s*$') {
                    $inVehicle = $true
                    $braceDepth = 0
                    $vehicleName = $Matches[1]
                    $props = @{
                        SourceFile = $file.FullName
                    }
                }
                continue
            }

            if ($line -eq '{') {
                $braceDepth++
                continue
            }

            if ($line -eq '}') {
                if ($braceDepth -gt 0) {
                    $braceDepth--
                    if ($braceDepth -eq 0) {
                        $displayName = if ($props.ContainsKey('displayName') -and -not [string]::IsNullOrWhiteSpace($props['displayName'])) {
                            [string]$props['displayName']
                        } else {
                            _FormatProjectZomboidDisplayName -Name $vehicleName
                        }

                        $category = ''
                        try {
                            $category = Split-Path -Path $file.DirectoryName -Leaf
                        } catch { $category = '' }

                        $results.Add([pscustomobject]@{
                            FullType        = "$moduleName.$vehicleName"
                            DisplayName     = $displayName
                            ListText        = "$displayName [$moduleName.$vehicleName]"
                            Module          = $moduleName
                            VehicleName     = $vehicleName
                            DisplayCategory = $category
                            Texture         = if ($props.ContainsKey('texture')) { [string]$props['texture'] } else { '' }
                            SourceFile      = $file.FullName
                        }) | Out-Null
                        $scan.DefinitionsAccepted++

                        $inVehicle = $false
                        $vehicleName = ''
                        $props = @{}
                    }
                }
                continue
            }

            if ($braceDepth -eq 1 -and $line -match '^([A-Za-z0-9_]+)\s*=\s*(.+?)(?:,)?$') {
                $props[$Matches[1]] = $Matches[2].Trim()
            }
        }
        if ($inVehicle) { $scan.DefinitionsUnfinished++ }
    }

    if ($scan.ScanOutcome -ne 'unavailable') {
        $scan.ReadOutcome = if ($scan.FilesUnreadable -gt 0) { 'partial' } else { 'complete' }
        $scan.ScanOutcome = if ($scan.DiscoveryOutcome -ne 'complete' -or $scan.FilesUnreadable -gt 0 -or $scan.DefinitionsUnfinished -gt 0) { 'partial' } else { 'no_detected_gaps' }
    }

    $catalog = @(
        $results |
        Sort-Object @{ Expression = { if ([string]::IsNullOrWhiteSpace($_.DisplayCategory)) { 'zzz_misc' } else { $_.DisplayCategory } } }, DisplayName, FullType -Unique
    )
    $script:ProjectZomboidVehicleCatalogCache.Clear()
    # Keep useful partial rows for this response, but allow a later retry.
    if($script:DesktopPzCache -and $latestTicks -ne (_DesktopPzScriptSignature $scriptsDir)){throw 'Vehicle scripts changed during the scan.'}
    if ($scan.ScanOutcome -eq 'no_detected_gaps') {
        _SaveProjectZomboidCatalogCache -CatalogName 'pz-vehicle-catalog' -CacheKey $cacheKey -Entries $catalog -Receipt $scan
        $script:ProjectZomboidVehicleCatalogCache[$cacheKey] = $catalog
    }
    _RememberProjectZomboidCatalogScanCompleteness -Kind Vehicle -CacheKey $cacheKey -Completeness $scan
    return $catalog
}

function _LoadPzBundledVanillaCatalog {
    param([ValidateSet('Item','Vehicle')][string]$Kind)
    $path=Join-Path (Split-Path -Parent $script:ModuleRoot) "Config\ProjectZomboidVanilla$($Kind)Catalog.json"
    $role=if($Kind -eq 'Item'){'pz_item_bundle'}else{'pz_vehicle_bundle'}
    Read-EccCatalogCache $script:CatalogState $role -Locate {param($file) $file} -Arguments @($path) -Resolve {
        param($data) _ResolveEccCachedAssetReferences -Document $data
    } | Where-Object { $_.FullType -and $_.ListText }
}

function Get-ProjectZomboidSpawnerCatalogs {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_pz
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan9 = [Ecc.Diagnostics]::Begin('function:Get-ProjectZomboidSpawnerCatalogs', 'SpawnerCatalogs.psm1:2361', $null)
        try {
        $bundledItems=@(_LoadPzBundledVanillaCatalog Item)
    $bundledVehicles=@(_LoadPzBundledVanillaCatalog Vehicle)
    if($bundledItems.Count -and $bundledVehicles.Count){_TraceEccCatalogDecision 'catalog-pz-bundled-selected' ($bundledItems.Count+$bundledVehicles.Count);return [pscustomobject]@{Items=$bundledItems;Vehicles=$bundledVehicles;CatalogCompleteness=[pscustomobject]@{Items=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Item -Source 'bundled' -RowCount $bundledItems.Count);Vehicles=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Vehicle -Source 'bundled' -RowCount $bundledVehicles.Count)}}}
    _TraceEccCatalogDecision 'catalog-pz-installed-selected'
    $items=@(_GetProjectZomboidItemCatalog -Profile $Profile)
    $vehicles=@(_GetProjectZomboidVehicleCatalog -Profile $Profile)
    $itemFallbackUsed = -not $items.Count
    $vehicleFallbackUsed = -not $vehicles.Count
    if ($itemFallbackUsed) { $items=@(_LoadPzBundledVanillaCatalog Item) }
    if ($vehicleFallbackUsed) { $vehicles=@(_LoadPzBundledVanillaCatalog Vehicle) }
    return [pscustomobject]@{
        Items    = $items
        Vehicles = $vehicles
        CatalogCompleteness = [pscustomobject]@{
            Items = _GetProjectZomboidCatalogCompletenessEnvelope -Kind Item -Source $(if ($itemFallbackUsed) { 'bundled_fallback' } else { 'installed' }) -FallbackUsed $itemFallbackUsed -RowCount $items.Count
            Vehicles = _GetProjectZomboidCatalogCompletenessEnvelope -Kind Vehicle -Source $(if ($vehicleFallbackUsed) { 'bundled_fallback' } else { 'installed' }) -FallbackUsed $vehicleFallbackUsed -RowCount $vehicles.Count
        }
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan9, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan9) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

function Get-ProjectZomboidSpawnerCatalogsFromCache {
    param([hashtable]$Profile)
    $resolutionLease=_EnterImageResolution catalog_pz
    try{

    # Vanilla choices belong to ECC, not the server's install or Workshop scan.
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan10 = [Ecc.Diagnostics]::Begin('function:Get-ProjectZomboidSpawnerCatalogsFromCache', 'SpawnerCatalogs.psm1:2386', $null)
        try {
        $bundledItems=@(_LoadPzBundledVanillaCatalog Item)
    $bundledVehicles=@(_LoadPzBundledVanillaCatalog Vehicle)
    if($bundledItems.Count -and $bundledVehicles.Count){_TraceEccCatalogDecision 'catalog-pz-bundled-selected' ($bundledItems.Count+$bundledVehicles.Count);return [pscustomobject]@{Items=$bundledItems;Vehicles=$bundledVehicles;CatalogCompleteness=[pscustomobject]@{Items=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Item -Source 'bundled' -RowCount $bundledItems.Count);Vehicles=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Vehicle -Source 'bundled' -RowCount $bundledVehicles.Count)}}}
    $gameRoot = ''
    try { $gameRoot = [string]$Profile.FolderPath } catch { $gameRoot = '' }
    if ([string]::IsNullOrWhiteSpace($gameRoot) -or -not (Test-Path -LiteralPath $gameRoot)) {
        $fallbackItems = @(_LoadPzBundledVanillaCatalog Item)
        $fallbackVehicles = @(_LoadPzBundledVanillaCatalog Vehicle)
        return [pscustomobject]@{ Items=$fallbackItems; Vehicles=$fallbackVehicles; CatalogCompleteness=[pscustomobject]@{Items=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Item -Source 'bundled_cache_fallback' -FallbackUsed $true -RowCount $fallbackItems.Count);Vehicles=(_GetProjectZomboidCatalogCompletenessEnvelope -Kind Vehicle -Source 'bundled_cache_fallback' -FallbackUsed $true -RowCount $fallbackVehicles.Count)} }
    }

    $assetManifest = _PZSharedLoadImportedItemTextureMap
    $assetSignature = ''
    try {
        if ($assetManifest) {
            $assetSignature = if ($assetManifest.PSObject.Properties.Name -contains 'SourceTicks') { [string]$assetManifest.SourceTicks } else { '' }
            if ([string]::IsNullOrWhiteSpace($assetSignature) -and $assetManifest.PSObject.Properties.Name -contains 'UpdatedAt') {
                $assetSignature = [string]$assetManifest.UpdatedAt
            }
        }
    } catch { $assetSignature = '' }

    $items = @()
    $itemScriptsDir = Join-Path $gameRoot 'media\scripts\generated\items'
    if (-not (Test-Path -LiteralPath $itemScriptsDir)) {
        $itemScriptsDir = Join-Path $gameRoot 'media\scripts\items'
    }
    if (Test-Path -LiteralPath $itemScriptsDir) {
        $itemLatestTicks = 0L
        try {
            $latestFile = Get-ChildItem -LiteralPath $itemScriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue |
                Sort-Object LastWriteTimeUtc -Descending |
                Select-Object -First 1
            if ($latestFile) { $itemLatestTicks = $latestFile.LastWriteTimeUtc.Ticks }
        } catch { }
        $itemCacheKey = "$gameRoot|$itemLatestTicks|$assetSignature"
        $items = @(_PZSharedLoadCatalogCache -CatalogName 'pz-item-catalog' -CacheKey $itemCacheKey | Where-Object { $null -ne $_ })
    }

    $vehicles = @()
    $vehicleScriptsDir = Join-Path $gameRoot 'media\scripts\generated\vehicles'
    if (-not (Test-Path -LiteralPath $vehicleScriptsDir)) {
        $vehicleScriptsDir = Join-Path $gameRoot 'media\scripts\vehicles'
    }
    if (Test-Path -LiteralPath $vehicleScriptsDir) {
        $vehicleManifest = _PZSharedLoadVehicleTextureMap
        $vehicleAssetSignature = ''
        try {
            if ($vehicleManifest) {
                $vehicleAssetSignature = if ($vehicleManifest.PSObject.Properties.Name -contains 'SourceTicks') { [string]$vehicleManifest.SourceTicks } else { '' }
                if ([string]::IsNullOrWhiteSpace($vehicleAssetSignature) -and $vehicleManifest.PSObject.Properties.Name -contains 'UpdatedAt') {
                    $vehicleAssetSignature = [string]$vehicleManifest.UpdatedAt
                }
            }
        } catch { $vehicleAssetSignature = '' }
        $vehicleLatestTicks = 0L
        try {
            $latestFile = Get-ChildItem -LiteralPath $vehicleScriptsDir -Recurse -File -Include *.txt -ErrorAction SilentlyContinue |
                Sort-Object LastWriteTimeUtc -Descending |
                Select-Object -First 1
            if ($latestFile) { $vehicleLatestTicks = $latestFile.LastWriteTimeUtc.Ticks }
        } catch { }
        $vehicleCacheKey = "$gameRoot|vehicles|$vehicleLatestTicks"
        $vehicles = @(_PZSharedLoadCatalogCache -CatalogName 'pz-vehicle-catalog' -CacheKey $vehicleCacheKey | Where-Object { $null -ne $_ })
        if ($vehicles -and $vehicles.Count -gt 0) {
            foreach ($vehicle in @($vehicles)) {
        if($script:Operation){$script:Operation.ThrowIfCancellationRequested()}
                try {
                    $resolvedPreviewPath = if ($vehicle.PSObject.Properties.Name -contains 'PreviewPath') { [string]$vehicle.PreviewPath } else { '' }
                } catch { $resolvedPreviewPath = '' }
                if ([string]::IsNullOrWhiteSpace($resolvedPreviewPath) -or -not (Test-Path -LiteralPath $resolvedPreviewPath)) {
                    $resolvedPreviewPath = _PZSharedResolveVehiclePreviewPath -FullType ([string]$vehicle.FullType) -VehicleName ([string]$vehicle.VehicleName) -DisplayName ([string]$vehicle.DisplayName) -VehicleManifest $vehicleManifest
                    if (-not [string]::IsNullOrWhiteSpace($resolvedPreviewPath)) {
                        try {
                            if ($vehicle.PSObject.Properties.Name -notcontains 'PreviewPath') {
                                $vehicle | Add-Member -NotePropertyName PreviewPath -NotePropertyValue $resolvedPreviewPath -Force
                            } else {
                                $vehicle.PreviewPath = $resolvedPreviewPath
                            }
                        } catch { }
                    }
                }
            }
        }
    }

    return [pscustomobject]@{
        Items    = $items
        Vehicles = $vehicles
        CatalogCompleteness = [pscustomobject]@{
            Items = _GetProjectZomboidCatalogCompletenessEnvelope -Kind Item -Source 'installed_cache' -RowCount $items.Count
            Vehicles = _GetProjectZomboidCatalogCompletenessEnvelope -Kind Vehicle -Source 'installed_cache' -RowCount $vehicles.Count
        }
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan10, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan10) }
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{if($resolutionLease.Scope.Outcome -eq 'returned'){$resolutionLease.Scope.Result='map_returned'};_ExitImageResolution $resolutionLease}
    }

function Set-EccSpawnerCatalogOperation {
    param($Operation,$LogQueue,[hashtable]$CacheHealth)
    $script:Operation=$Operation
    $script:CatalogState.Queue=$LogQueue
    $script:CatalogState.Visit=$CacheHealth
}
function Get-EccSpawnerPreviewPath {
    param($Entry,[string]$Game,[string]$Kind)
    $role=if($Kind -eq 'Vehicle'){'preview_vehicle'}elseif($Game -eq 'Minecraft'){'preview_mc'}elseif($Game -eq 'Hytale'){'preview_hy'}elseif($Game -eq 'PZ' -or $Game -eq 'ProjectZomboid'){'preview_pz'}else{'preview_other'}
    $resolutionLease=_EnterImageResolution $role;$path=$null
    try{
    if($Kind -eq 'Vehicle'){
        if($Entry.PreviewPath -and (Test-Path -LiteralPath $Entry.PreviewPath)){_ImageResolutionCount lookup_direct;$path=[string]$Entry.PreviewPath;return $path}
        $path=_PZSharedResolveVehiclePreviewPath -FullType ([string]$Entry.FullType) -VehicleName ([string]$Entry.VehicleName) -DisplayName ([string]$Entry.DisplayName) -VehicleManifest (_PZSharedLoadVehicleTextureMap)
        return $path
    }
    if($Entry.IconPath -and (Test-Path -LiteralPath $Entry.IconPath)){_ImageResolutionCount lookup_direct;$path=[string]$Entry.IconPath;return $path}
    switch($Game){
        Minecraft {$path=_MinecraftSharedResolveItemPreviewPath -ItemId ([string]$Entry.ItemId) -FullType ([string]$Entry.FullType)}
        Hytale {$path=_HytaleSharedResolveItemPreviewPath -ItemId ([string]$Entry.ItemId) -FullType ([string]$Entry.FullType)}
        default {$path=_PZSharedResolveItemPreviewPath -ItemName ([string]$Entry.ItemName) -IconName ([string]$Entry.IconName) -AssetManifest (_PZSharedLoadImportedItemTextureMap)}
    }
    return $path
    }catch{Set-EccImageResolutionFailure $resolutionLease.Scope $_;throw}
    finally{
        $resolutionLease.Scope.Result=if($path){'path_returned'}else{'optional_none'}
        if(-not $path){_ImageResolutionCount optional_absent}
        _ExitImageResolution $resolutionLease
        $script:LastPreviewResolution=$resolutionLease.Scope.Receipt
    }
}
function Get-EccSpawnerPreviewEvidence {if($script:LastPreviewResolution){return $script:LastPreviewResolution.Clone()}}
Export-ModuleMember -Function Get-ProjectZomboidSpawnerCatalogs,Get-ProjectZomboidSpawnerCatalogsFromCache,Get-MinecraftSpawnerCatalogs,Get-MinecraftSpawnerCatalogsFromCache,Get-HytaleSpawnerCatalogs,Get-HytaleSpawnerCatalogsFromCache,Get-EccSpawnerPreviewPath,Get-EccSpawnerPreviewEvidence,Set-EccSpawnerCatalogOperation
