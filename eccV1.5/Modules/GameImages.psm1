if (-not ('Ecc.Diagnostics' -as [type])) { Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1') }
# Windows PowerShell 5.1. Source game files are read-only; all output is inside ECC.
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.Drawing
$script:ImageModuleRoot = $PSScriptRoot
Import-Module (Join-Path $PSScriptRoot 'ImageResolution.psm1') -ErrorAction Stop

function _ImageStatus($State, [string]$Message) {
    if ($State -and $State.Operation) {
        if (-not $State.Committing) { $State.Operation.ThrowIfCancellationRequested() }
        $State.Operation.Report($Message)
    }
    if ($State -and $State.Cancel) { throw [OperationCanceledException]::new('Cancelled.') }
    if ($State -and $State.Messages) { $State.Messages.Enqueue($Message) }
}

function _ImageWriteJson($Path, $Value) {
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='failed'
    try{
        [IO.File]::WriteAllText($Path, ($Value | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        $classicOutcome='completed'
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('GameImages.psm1','Write the image manifest to the staging folder','The staged image manifest could not be written. Check the staging folder and available disk space before rebuilding images.',$classicStart,$classicOutcome)}
        }catch{}
    }
}

function _ImageCopy($InputPath, $OutputPath) {
    # Decode first so damaged files cannot replace working images.
    $image = $null
    try { $image = [Drawing.Image]::FromFile($InputPath) } finally { if ($image) { $image.Dispose() } }
    [IO.Directory]::CreateDirectory((Split-Path -Parent $OutputPath)) | Out-Null
    Copy-Item -LiteralPath $InputPath -Destination $OutputPath -Force -ErrorAction Stop
}

function _ImageArchiveEntry($Entry, $OutputPath) {
    if ($Entry.Length -gt 64MB) { throw 'Image archive entry exceeds 64 MB.' }
    [IO.Directory]::CreateDirectory((Split-Path -Parent $OutputPath)) | Out-Null
    $source = $null; $target = $null
    try { $source=$Entry.Open(); $target=[IO.File]::Create($OutputPath); $source.CopyTo($target) }
    finally { if ($target) { $target.Dispose() }; if ($source) { $source.Dispose() } }
}

function _ImageReadJsonEntry($Entry,$Resolution=$null) {
    Add-EccImageResolution $Resolution json_read
    if ($Entry.Length -gt 4MB) { Add-EccImageResolution $Resolution json_oversized;return $null }
    $reader=$null;$reading=$true
    try {
        $reader = [IO.StreamReader]::new($Entry.Open())
        $raw=$reader.ReadToEnd();$reading=$false;$jsonErrors=@()
        $value=$raw | ConvertFrom-Json -ErrorVariable jsonErrors
        if($jsonErrors.Count){Add-EccImageResolution $Resolution json_invalid}
        elseif($null -eq $value){Add-EccImageResolution $Resolution json_empty}
        else{Add-EccImageResolution $Resolution json_ok}
        return $value
    }catch{Add-EccImageResolution $Resolution $(if($reading){'json_unreadable'}else{'json_invalid'});throw}
    finally { if($reader){$reader.Dispose()} }
}

function _ImageName([string]$Name) { return ($Name -replace '[^A-Za-z0-9_.-]', '_') }

function Find-EccGameImageSource {
    param([Parameter(Mandatory=$true)][hashtable]$Profile, $Operation=$null)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan1 = [Ecc.Diagnostics]::Begin('function:Find-EccGameImageSource', 'GameImages.psm1:45', $null)
        try {
        $game=[string]$Profile.KnownGame
    $discoveryState=@{Operation=$Operation}
    _ImageStatus $discoveryState "Locating $game client image assets"
    $candidates=[Collections.Generic.List[string]]::new()
    $appData=[Environment]::GetFolderPath('ApplicationData')
    $profileFolder=[Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
    if ($game -eq 'Minecraft') {
        $versions=Join-Path $appData '.minecraft\versions'
        if (Test-Path -LiteralPath $versions) {
            foreach ($version in Get-ChildItem -LiteralPath $versions -Directory | Sort-Object @{Expression={if($_.Name -match '^\d+\.\d+(?:\.\d+)?$'){0}else{1}}}, @{Expression={$_.LastWriteTimeUtc};Descending=$true}) {
                _ImageStatus $discoveryState "Checking Minecraft version $($version.Name)"
                $jar=Join-Path $version.FullName ($version.Name+'.jar')
                if (Test-Path -LiteralPath $jar) { $candidates.Add($version.FullName) }
            }
        }
    } elseif ($game -eq 'Hytale') {
        foreach ($channel in @('release','pre-release')) {
            $candidates.Add((Join-Path $appData "Hytale\install\$channel\package\game\latest"))
        }
    } elseif ($game -eq 'ProjectZomboid') {
        if ($profileFolder) { $candidates.Add([IO.Path]::Combine((Split-Path -Parent $profileFolder), 'ProjectZomboid')) }
        $steamRoots=@()
        foreach ($key in @(@('HKCU:\Software\Valve\Steam','SteamPath'),@('HKLM:\SOFTWARE\WOW6432Node\Valve\Steam','InstallPath'))) {
            try { $steamRoots += [string](Get-ItemProperty -LiteralPath $key[0] -Name $key[1] -ErrorAction Stop).($key[1]) } catch { }
        }
        foreach ($programFiles in @(${env:ProgramFiles(x86)},$env:ProgramFiles)) { if ($programFiles) { $steamRoots += Join-Path $programFiles 'Steam' } }
        foreach ($steam in @($steamRoots | Where-Object { $_ } | Select-Object -Unique)) {
            $candidates.Add((Join-Path $steam 'steamapps\common\ProjectZomboid'))
            $libraries=Join-Path $steam 'steamapps\libraryfolders.vdf'
            if (Test-Path -LiteralPath $libraries) {
                foreach ($line in Get-Content -LiteralPath $libraries) {
                    if ($line -match '"path"\s+"([^"]+)"') { $library=$Matches[1] -replace '\\\\','\';$candidates.Add((Join-Path $library 'steamapps\common\ProjectZomboid')) }
                }
            }
        }
    }
    # Some dedicated servers include client assets. Accept them only after checking.
    if ($profileFolder) { $candidates.Add($profileFolder) }
    foreach ($candidate in @($candidates | Select-Object -Unique)) {
        _ImageStatus $discoveryState "Checking image assets in $candidate"
        if (-not (Test-Path -LiteralPath $candidate -PathType Container)) { continue }
        $found=$false
        if ($game -eq 'ProjectZomboid') {
            $found=(Test-Path -LiteralPath (Join-Path $candidate 'media\texturepacks')) -or (Test-Path -LiteralPath (Join-Path $candidate 'media\textures'))
        } elseif ($game -eq 'Hytale') {
            $found=(Test-Path -LiteralPath (Join-Path $candidate 'Assets.zip')) -or (Test-Path -LiteralPath (Join-Path $candidate 'Common\Icons')) -or (Test-Path -LiteralPath (Join-Path $candidate 'Assets\Common\Icons'))
            if (-not $found -and $candidate -eq $profileFolder -and $Profile.AssetFile) {
                $asset=[Environment]::ExpandEnvironmentVariables([string]$Profile.AssetFile)
                if (-not [IO.Path]::IsPathRooted($asset)) { $asset=Join-Path $candidate $asset }
                $found=Test-Path -LiteralPath $asset -PathType Leaf
            }
        } elseif ($game -eq 'Minecraft') {
            foreach ($jar in Get-ChildItem -LiteralPath $candidate -Filter '*.jar' -File) {
                _ImageStatus $discoveryState "Checking client archive $($jar.Name)"
                $zip=$null
                try {
                    $zip=[IO.Compression.ZipFile]::OpenRead($jar.FullName)
                    $found=@($zip.Entries | Where-Object { $_.FullName -match '^assets/minecraft/textures/(item|block)/.+\.png$' } | Select-Object -First 1).Count -gt 0
                } catch { } finally { if ($zip) { $zip.Dispose() } }
                if ($found) { break }
            }
        }
        if ($found) { return $( $__eccDiagResult1 = [pscustomobject]@{Path=$candidate;Message='Found game image assets. Verify the client version, or browse to another installation.'}; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 ) }
    }
    return $( $__eccDiagResult1 = [pscustomobject]@{Path='';Message='Client image assets were not found. Browse to the installed game client folder. The server profile stays unchanged.'}; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan1, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan1) }
    }

function _ImageZipBuild($ArchivePath, $Game, $Stage, $Map, $State) {
    $resolution=New-EccImageResolution $(if($Game -eq 'Minecraft'){'archive_mc'}else{'archive_hy'})
    $zip=$null
    try{
    _ImageStatus $State "Reading $ArchivePath"
    $zip = [IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        $textures=@{}; $models=@{}; $definitions=@{}
        foreach ($entry in $zip.Entries) {
            if ($State -and $State.Operation) { $State.Operation.ThrowIfCancellationRequested() }
            $name=$entry.FullName.Replace('\','/')
            if ($Game -eq 'Minecraft' -and $name -match '^assets/minecraft/textures/(item|block)/(.+)\.png$') {
                $key=$Matches[1]+'/'+$Matches[2]
                $textures[$key]=$entry
            } elseif ($Game -eq 'Minecraft' -and $name -match '^assets/minecraft/models/(.+)\.json$') {
                $models[$Matches[1]]=$entry
            } elseif ($Game -eq 'Hytale' -and $name -match '^(?:Assets/)?Common/Icons/(?:ItemsGenerated|Items)/(.+)\.png$') {
                $textures[$Matches[1]]=$entry
            } elseif ($Game -eq 'Hytale' -and $name -match '^(?:Assets/)?Server/Item/Items/(.+)\.json$') {
                $definitions[[IO.Path]::GetFileNameWithoutExtension($name)]=$entry
            }
        }
        $resolved=@{}
        foreach ($key in @($textures.Keys | Sort-Object)) {
            _ImageStatus $State "Extracting $Game image: $key"
            $file=(_ImageName $key)+'.png'
            $path=Join-Path $Stage "Items\$file"
            _ImageArchiveEntry $textures[$key] $path
            Add-EccImageResolution $resolution direct
            $resolved[$key]="Items\$file"
            $id=($key -split '/')[-1]
            # Item textures win over block textures sharing a name.
            if (-not $Map.ContainsKey($id) -or $key.StartsWith('item/')) { $Map[$id]=$resolved[$key] }
            if ($Game -eq 'Minecraft') { $Map['minecraft:'+$id]=$Map[$id] }
        }
        if ($Game -eq 'Minecraft') {
            foreach ($key in @($models.Keys | Where-Object { $_ -like 'item/*' })) {
                Add-EccImageResolution $resolution models
                _ImageStatus $State "Resolving Minecraft model $key"
                $modelKey=$key; $textureMap=@{}; $textureOrigin=@{}; $visited=@{}
                for ($depth=0; $depth -lt 16 -and $models.ContainsKey($modelKey) -and -not $visited.ContainsKey($modelKey); $depth++) {
                    $visited[$modelKey]=$true
                    $model=_ImageReadJsonEntry $models[$modelKey] $resolution
                    if ($model.textures) { foreach ($p in $model.textures.PSObject.Properties) { if (-not $textureMap.ContainsKey($p.Name)) { $textureMap[$p.Name]=[string]$p.Value;$textureOrigin[$p.Name]=$visited.Count } } }
                    $modelKey=([string]$model.parent -replace '^minecraft:', '')
                }
                if($modelKey){
                    if($visited.ContainsKey($modelKey)){Add-EccImageResolution $resolution parent_cycle}
                    elseif($depth -ge 16){Add-EccImageResolution $resolution parent_depth}
                    elseif(-not $models.ContainsKey($modelKey)){Add-EccImageResolution $resolution parent_missing}
                }
                $mapped=$false
                foreach ($slot in @('layer0','all','particle','top','side')) {
                    $value=[string]$textureMap[$slot]
                    $inheritedTexture=$textureOrigin[$slot] -gt 1
                    $references=@{}
                    # This observer does not change the existing depth-limited walk.
                    $referenceCycle=$false
                    for ($depth=0; $depth -lt 16 -and $value.StartsWith('#'); $depth++) {if($references.ContainsKey($value)){$referenceCycle=$true};$references[$value]=$true;$referenceKey=$value.Substring(1);if($textureOrigin[$referenceKey] -gt 1){$inheritedTexture=$true};$next=[string]$textureMap[$referenceKey];if(-not $next){Add-EccImageResolution $resolution reference_missing};$value=$next}
                    if($referenceCycle){Add-EccImageResolution $resolution reference_cycle}
                    elseif($depth -ge 16 -and $value.StartsWith('#')){Add-EccImageResolution $resolution reference_depth}
                    $value=$value -replace '^minecraft:', ''
                    if ($resolved.ContainsKey($value)) { $id=$key.Substring(5); $Map[$id]=$resolved[$value];$Map['minecraft:'+$id]=$resolved[$value];$mapped=$true;Add-EccImageResolution $resolution $(if($inheritedTexture){'inherited'}else{'direct'});break }
                }
                if(-not $mapped){Add-EccImageResolution $resolution unresolved}
            }
        } else {
            foreach ($id in @($definitions.Keys)) {
                Add-EccImageResolution $resolution models
                _ImageStatus $State "Resolving Hytale icon $id"
                $current=$id; $seen=@{}
                for ($depth=0; $depth -lt 16 -and $definitions.ContainsKey($current) -and -not $seen.ContainsKey($current); $depth++) {
                    $seen[$current]=$true
                    $definition=_ImageReadJsonEntry $definitions[$current] $resolution
                    $icon=[string]$definition.Icon
                    if ($icon) {
                        $icon=$icon.Replace('\','/') -replace '^(?:Common/)?Icons/(?:ItemsGenerated|Items)/','' -replace '\.png$',''
                        if ($resolved.ContainsKey($icon)) { $Map[$id]=$resolved[$icon];Add-EccImageResolution $resolution $(if($seen.Count -gt 1){'inherited'}else{'direct'}) }else{Add-EccImageResolution $resolution unresolved}
                        break
                    }
                    $current=[string]$definition.Parent
                }
                if(-not $icon){
                    Add-EccImageResolution $resolution unresolved
                    if($current -and $seen.ContainsKey($current)){Add-EccImageResolution $resolution parent_cycle}
                    elseif($depth -ge 16 -and $current){Add-EccImageResolution $resolution parent_depth}
                    elseif($current -and -not $definitions.ContainsKey($current)){Add-EccImageResolution $resolution parent_missing}
                    elseif(-not $current){Add-EccImageResolution $resolution optional_absent}
                }
            }
        }
    } finally { $zip.Dispose() }
    $resolution.Result='map_returned'
    }catch{Set-EccImageResolutionFailure $resolution $_;throw}
    finally{Complete-EccImageResolution $resolution $State}
}

function _TraceImageDecision {
    param($State,[string]$Event,[long]$Count=1)
    try{if($State.Operation){[void]$State.Operation.TraceDecision($Event,$Count)}}catch{}
}

function _ExtractPzImagePack {
    param([string]$InputPath,[string]$OutputPath,$State,[guid]$BuildId=[guid]::Empty)
    $receipt=@{}
    try { return [EccGameImages.PackReader]::Extract($InputPath,$OutputPath,$receipt) }
    finally {
        # This is one pack receipt, not a complete-source or durable-install
        # acknowledgement. The synchronous decoder has no cancellation token.
        $receipt['buildId']=if($BuildId -ne [guid]::Empty){$BuildId.ToString('N')}else{$null}
        try{if($State){
            if($State.PackExtractionBuildId -cne $receipt.buildId){$State.PackExtractionEvidence=$null;$State.PackExtractionTotals=$null;$State.PackExtractionBuildId=$receipt.buildId}
            $prior=$null;if($State.PackExtractionEvidence){$prior=$State.PackExtractionEvidence.Latest}
            $State.PackExtractionEvidence=@{Latest=$receipt.Clone();Previous=$prior}
            if(-not $State.PackExtractionTotals){$State.PackExtractionTotals=@{Attempts=0L;Returned=0L;Failed=0L;WriteReturns=0L;ExtractorWritten=0L}}
            $totals=$State.PackExtractionTotals;$totals.Attempts++
            if($receipt.outcome -eq 'returned'){$totals.Returned++}else{$totals.Failed++}
            if($receipt.ContainsKey('writeReturns')){$totals.WriteReturns+=[long]$receipt.writeReturns}
            if($null -ne $receipt.returnedWritten){$totals.ExtractorWritten+=[long]$receipt.returnedWritten}
        }}catch{}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::PzPackOutcome($receipt)}}catch{}
        # Report once through the existing owner. Reporting cannot introduce an
        # extra cancellation check after a completed pack or mask its failure.
        try{if($State -and $receipt.ContainsKey('pagesCompleted')){
            $pages=if($null -ne $receipt.pagesDeclared){[string]$receipt.pagesDeclared}else{'unknown'}
            $summary='PZ texture pack: outcome={0}; pages completed={1}/{2}; item sprites selected={3}; image writes returned={4}. Cancellation inside the decoder and full source coverage are unverified.' -f $receipt.outcome,$receipt.pagesCompleted,$pages,$receipt.itemsSelected,$receipt.writeReturns
            if($State.Operation){$State.Operation.Report($summary)}
            if($State.Messages){$State.Messages.Enqueue($summary)}
        }}catch{}
    }
}
function Invoke-EccGameImageBuild {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][hashtable]$Profile, [string]$SourceFolder='', $State=$null)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan2=$null
        try{$__eccDiagSpan2 = [Ecc.Diagnostics]::Begin('function:Invoke-EccGameImageBuild', 'GameImages.psm1:190', $null)}catch{}
        $imageClock=[Diagnostics.Stopwatch]::StartNew()
        $imagePrepared=$false;$imageFailed=$false
        # Fixed scalar evidence belongs to this invocation, never a global last
        # result. Returned copy/commit calls do not certify durability, complete
        # source coverage or a transaction across images and both manifests.
        $imageReceipt=@{Id=[guid]::NewGuid().ToString('N');StartedUtc=[datetime]::UtcNow;EndedUtc=$null;ElapsedMs=$null;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Phase='validate';Outcome='running';Stage='not_created';Cleanup='not_attempted';PrimaryFailure=$false;CleanupFailure=$false;ArchiveAttempts=0L;ArchiveReturns=0L;ArchiveFailures=0L;FailedArchiveMapGrowth=$null;SourceProvenance='not_observed';ImageCopyAttempts=0L;ImageCopyReturns=0L;PreservedImages=0L;ManifestAttempts=0L;ManifestReturns=0L;Manifests=@{items='not_attempted';vehicles='not_attempted'};InstallMs=$null;ManifestMs=$null;CleanupMs=$null}
        _TraceImageDecision $State 'image-build-start'
        try {
        $ErrorActionPreference='Stop'
    $game=([string]$Profile.KnownGame -replace '[^A-Za-z]','')
    if ($game -notin @('Minecraft','Hytale','ProjectZomboid')) { throw 'Choose a Minecraft, Hytale, or Project Zomboid profile.' }
    _TraceImageDecision $State ('image-build-'+$game.ToLowerInvariant())
    if (-not $SourceFolder) {
        $imageReceipt.Phase='discovery'
        $discovery=Find-EccGameImageSource -Profile $Profile -Operation $(if($State){$State.Operation})
        $SourceFolder=$discovery.Path
        if (-not $SourceFolder) { throw $discovery.Message }
    }
    $source=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($SourceFolder))
    if (-not (Test-Path -LiteralPath $source -PathType Container)) { throw 'The profile game folder is unavailable. Choose its current folder.' }
    $eccRoot=Split-Path -Parent $script:ImageModuleRoot
    $cacheRoot=Join-Path $eccRoot 'Config\AssetCache'
    [Ecc.Diagnostics]::AssertPortableWrite($eccRoot,$cacheRoot)
    if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $script:ImageModuleRoot 'ConfigFiles.cs') -ErrorAction Stop}
    $tempRoot=[Ecc.ConfigFiles]::GameWork($eccRoot,'Images')
    $stage=Join-Path $tempRoot ([guid]::NewGuid().ToString('N'))
    $items=@{}; $vehicles=@{}; $warnings=[Collections.Generic.List[string]]::new()
    $usedSource=$source
    $count=0
    $imagePrimary=$null;$imageCleanupError=$null;$imageResult=$null
    try {
        $imageReceipt.Phase='stage';$imageReceipt.Stage='create_attempted'
        [IO.Directory]::CreateDirectory($stage) | Out-Null
        $imageReceipt.Stage='created';$imageReceipt.Phase='extract'
        _ImageStatus $State "Finding $game images in $source"
        if ($game -eq 'Minecraft') {
            $archives=@(Get-ChildItem -LiteralPath $source -Filter '*.jar' -File -Recurse | Sort-Object LastWriteTimeUtc -Descending)
            $versionHint=''
            foreach ($archive in $archives) { if ($archive.Name -match '(?:forge-|minecraft_server[.-]|server-)(1\.\d+(?:\.\d+)?)') { $versionHint=$Matches[1];break } }
            $versions=Join-Path ([Environment]::GetFolderPath('ApplicationData')) '.minecraft\versions'
            if ((Test-Path -LiteralPath $versions) -and -not $versions.StartsWith($source,[StringComparison]::OrdinalIgnoreCase)) {
                $archives+=@(Get-ChildItem -LiteralPath $versions -Filter '*.jar' -File -Recurse | Where-Object { -not $versionHint -or $_.BaseName -eq $versionHint } | Sort-Object LastWriteTimeUtc -Descending)
            }
            $imageReceipt.FailedArchiveMapGrowth=0L
            foreach ($archive in $archives) {
                $imageReceipt.ArchiveAttempts++;$mapBefore=$items.Count
                try { _ImageZipBuild $archive.FullName $game $stage $items $State;$imageReceipt.ArchiveReturns++ }
                catch [OperationCanceledException] {
                    $imageReceipt.ArchiveFailures++;$imageReceipt.FailedArchiveMapGrowth+=[Math]::Max(0,$items.Count-$mapBefore)
                    $imageReceipt.SourceProvenance='unverified_after_archive_failure';throw
                }
                catch {
                    # Rejected extraction may already have written files/maps.
                    # Do not label a later fallback as the sole verified source.
                    $imageReceipt.ArchiveFailures++;$imageReceipt.FailedArchiveMapGrowth+=[Math]::Max(0,$items.Count-$mapBefore)
                    $imageReceipt.SourceProvenance='unverified_after_archive_failure'
                    _TraceImageDecision $State 'image-archive-rejected';$warnings.Add("$($archive.Name): $($_.Exception.Message)"); continue
                }
                if ($items.Count -gt 0) {
                    if(-not $imageReceipt.ArchiveFailures){$imageReceipt.SourceProvenance='accepted_archive_not_complete_coverage'}
                    $usedSource=$archive.FullName
                    if (-not $versionHint -and -not $archive.FullName.StartsWith($source.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)) { $warnings.Add('Used a locally installed client. Verify that its version matches the server; Browse can select a specific version.') }
                    break
                }
            }
            if ($items.Count -eq 0) { throw 'No Minecraft client textures found. Dedicated-server JARs may omit images. Browse to the matching client version folder.' }
        } elseif ($game -eq 'Hytale') {
            $profileSource=[Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
            $assets=if ($Profile.AssetFile -and $source.TrimEnd('\') -eq $profileSource.TrimEnd('\')) { [Environment]::ExpandEnvironmentVariables([string]$Profile.AssetFile) } else { 'Assets.zip' }
            $archivePath=if ([IO.Path]::IsPathRooted($assets)) { $assets } else { Join-Path $source $assets }
            if (-not (Test-Path -LiteralPath $archivePath -PathType Leaf)) { $archivePath=Join-Path (Split-Path -Parent $source) 'Assets.zip' }
            if (Test-Path -LiteralPath $archivePath -PathType Leaf) {
                $imageReceipt.ArchiveAttempts++
                try{_ImageZipBuild $archivePath $game $stage $items $State;$imageReceipt.ArchiveReturns++;$usedSource=$archivePath}
                catch{$imageReceipt.ArchiveFailures++;$imageReceipt.SourceProvenance='unverified_after_archive_failure';throw}
            }
            foreach ($relative in @('Assets\Common\Icons\ItemsGenerated','Common\Icons\ItemsGenerated','Assets\Common\Icons\Items','Common\Icons\Items')) {
                $loose=Join-Path $source $relative
                if (Test-Path -LiteralPath $loose) { foreach ($file in Get-ChildItem -LiteralPath $loose -File -Filter '*.png' -Recurse) { _ImageStatus $State "Copying Hytale icon $($file.Name)"; $name=(_ImageName $file.BaseName)+'.png';_ImageCopy $file.FullName (Join-Path $stage "Items\$name");$items[$file.BaseName]="Items\$name" } }
            }
            if ($items.Count -eq 0) { throw 'No Hytale icons found. Browse to the folder containing Assets.zip or extracted Common assets.' }
        } else {
            if (-not ('EccGameImages.PackReader' -as [type])) { Add-Type -LiteralPath (Join-Path $script:ImageModuleRoot 'PzImagePack.cs') -ReferencedAssemblies System.Drawing }
            $roots=@($source)
            $client=Join-Path (Split-Path -Parent $source) 'ProjectZomboid'
            if ($client -ne $source -and (Test-Path -LiteralPath $client)) { $roots += $client }
            foreach ($root in $roots) {
                $packs=Join-Path $root 'media\texturepacks'
                if (Test-Path -LiteralPath $packs) {
                    foreach ($pack in Get-ChildItem -LiteralPath $packs -File -Filter '*.pack' | Sort-Object Name) {
                        _ImageStatus $State "Unpacking PZ icons: $($pack.Name)"
                        try { $packWritten=_ExtractPzImagePack $pack.FullName (Join-Path $stage 'TexturePackItems') $State ([guid]$imageReceipt.Id) }
                        catch { $warnings.Add("$($pack.Name): $($_.Exception.Message)") }
                    }
                }
                $textures=Join-Path $root 'media\textures'
                if (Test-Path -LiteralPath $textures) {
                    foreach ($file in Get-ChildItem -LiteralPath $textures -File -Filter '*.png' -Recurse) {
                        _ImageStatus $State "Copying PZ texture: $($file.Name)"
                        $relative=$file.FullName.Substring($textures.Length).TrimStart('\')
                        if ($file.BaseName -like 'Item_*') { _ImageCopy $file.FullName (Join-Path $stage ('TexturePackItems\'+(_ImageName $file.Name))) }
                        elseif ($relative -match '(?i)^vehicles\\') { $name=(_ImageName $file.BaseName)+'.png';_ImageCopy $file.FullName (Join-Path $stage "VehiclePreviews\$name");$vehicles[$file.BaseName]="VehiclePreviews\$name";$vehicles[($file.BaseName -replace '[^a-zA-Z0-9]','').ToLowerInvariant()]="VehiclePreviews\$name" }
                    }
                }
            }
            $itemDir=Join-Path $stage 'TexturePackItems'
            if (Test-Path -LiteralPath $itemDir) { foreach ($file in Get-ChildItem -LiteralPath $itemDir -File -Filter '*.png') { $items[$file.BaseName]='TexturePackItems\'+$file.Name;$items[($file.BaseName -replace '^Item_','')]='TexturePackItems\'+$file.Name } }
            # Link vehicle script IDs to their first available skin texture.
            foreach ($root in $roots) {
                $scripts=Join-Path $root 'media\scripts'
                if (-not (Test-Path -LiteralPath $scripts)) { continue }
                foreach ($file in Get-ChildItem -LiteralPath $scripts -File -Filter '*.txt' -Recurse) {
                    _ImageStatus $State "Mapping PZ vehicles: $($file.Name)"
                    $text=(Get-Content -LiteralPath $file.FullName -Raw) -replace '(?m)//.*$',''
                    $module='Base';if ($text -match '(?m)^\s*module\s+(\w+)') { $module=$Matches[1] }
                    foreach ($definition in [regex]::Matches($text,'(?ms)^\s*vehicle\s+(\w+)\s*\{(.*?)(?=^\s*vehicle\s+\w+\s*\{|\z)')) {
                        foreach ($texture in [regex]::Matches($definition.Groups[2].Value,'(?im)\btexture\s*=\s*([^,\r\n}]+)')) {
                            $name=[IO.Path]::GetFileNameWithoutExtension($texture.Groups[1].Value.Trim().Trim('"'))
                            $match=$null
                            foreach ($candidate in @($name,($name -replace '^Vehicles_',''),(($name -replace '[^A-Za-z0-9]','').ToLowerInvariant()))) { if ($vehicles.ContainsKey($candidate)) { $match=$vehicles[$candidate];break } }
                            if ($match) { $vehicles[$module+'.'+$definition.Groups[1].Value]=$match;$vehicles[$definition.Groups[1].Value]=$match;break }
                        }
                    }
                }
            }
            if ($items.Count -eq 0 -and $vehicles.Count -eq 0) { throw ('No supported PZ images found. Browse to the client install folder. '+($warnings -join '; ')) }
            if ($vehicles.Count) { $warnings.Add('PZ vehicle images extracted from the game are texture sheets; existing rendered previews are retained.') }
        }
        $imageReceipt.Phase='validate_images'
        _ImageStatus $State 'Validating extracted images...'
        $files=@(Get-ChildItem -LiteralPath $stage -File -Filter '*.png' -Recurse)
        $validated=0
        foreach ($file in $files) {
            _ImageStatus $State "Validating image $($file.Name)"
            if($State -and $State.Operation){$State.Operation.Report('Validating extracted images', $validated, $files.Count)}
            $image=$null;try { $image=[Drawing.Image]::FromFile($file.FullName) } finally { if ($image) { $image.Dispose() } };$validated++
        }
        _ImageStatus $State 'Installing images into ECC...'
        # Finish this installation once writes start; cancellation must not split image/manifest writes.
        if($State){$State.Committing=$true}
        $destination=Join-Path $cacheRoot $game
        [Ecc.Diagnostics]::AssertPortableWrite($eccRoot,$destination)
        [Ecc.Diagnostics]::AssertPortableWrite($cacheRoot,$destination)
        $imageReceipt.Phase='destination'
        [IO.Directory]::CreateDirectory($destination) | Out-Null
        $imageReceipt.Phase='install';$installClock=[Diagnostics.Stopwatch]::StartNew()
        try{
        foreach ($file in $files) {
            if($State -and $State.Operation){$State.Operation.Report('Installing images (finishing this commit before closing)', $count, $files.Count)}
            $relative=$file.FullName.Substring($stage.Length).TrimStart('\')
            $target=Join-Path $destination $relative
            [Ecc.Diagnostics]::AssertPortableWrite($destination,$target)
            if ($relative.StartsWith('VehiclePreviews\') -and (Test-Path -LiteralPath $target)) { $imageReceipt.PreservedImages++;continue }
            $imageReceipt.ImageCopyAttempts++
            _ImageCopy $file.FullName $target; $count++;$imageReceipt.ImageCopyReturns++
        }
        }finally{$imageReceipt.InstallMs=$installClock.Elapsed.TotalMilliseconds}
        $imageReceipt.Phase='manifests';$manifestClock=[Diagnostics.Stopwatch]::StartNew()
        try{
        foreach ($kind in @('items','vehicles')) {
            $map=if ($kind -eq 'items') { $items } else { $vehicles }
            if ($map.Count -eq 0) { continue }
            $field=if ($kind -eq 'vehicles') { 'VehicleTextureByName' } elseif ($game -eq 'Hytale') { 'ItemIconByName' } else { 'ItemTextureByName' }
            $name=if ($kind -eq 'vehicles') { 'vehicle-texture-manifest.json' } elseif ($game -eq 'Hytale') { 'item-icon-manifest.json' } else { 'item-texture-manifest.json' }
            $manifestPath=Join-Path $destination $name
            [Ecc.Diagnostics]::AssertPortableWrite($destination,$manifestPath)
            $merged=@{}
            if (Test-Path -LiteralPath $manifestPath) {
                try { $old=Get-Content -LiteralPath $manifestPath -Raw|ConvertFrom-Json; foreach ($prop in $old.$field.PSObject.Properties) { $merged[$prop.Name]=$prop.Value };_TraceImageDecision $State 'image-manifest-read' $merged.Count } catch { _TraceImageDecision $State 'image-manifest-rebuild';$warnings.Add("Old $name could not be read; rebuilding its mapping.") }
            }
            foreach ($key in $map.Keys) {
                # Keep already-installed rendered vehicle previews when possible.
                if ($kind -eq 'vehicles' -and $merged.ContainsKey($key)) {
                    $existing=[string]$merged[$key]
                    if ($existing -match '(?i)(?:^|[\\/])(Config[\\/]AssetCache[\\/].+)$') { $existing=Join-Path $eccRoot $Matches[1] }
                    if (Test-Path -LiteralPath $existing -PathType Leaf) { continue }
                }
                $merged[$key]="Config\AssetCache\$game\$($map[$key])"
            }
            # Retained mappings also need rebasing when this ECC copy was moved.
            foreach ($key in @($merged.Keys)) {
                $value=[string]$merged[$key]
                if ($value -match '(?i)(?:^|[\\/])(Config[\\/]AssetCache[\\/].+)$') { $merged[$key]=$Matches[1] -replace '/', '\' }
            }
            $manifest=@{UpdatedAt=(Get-Date).ToString('o')};$manifest[$field]=$merged
            $pending=Join-Path $stage $name;_ImageWriteJson $pending $manifest
            $imageReceipt.ManifestAttempts++;$imageReceipt.Manifests[$kind]='attempted'
            if (Test-Path -LiteralPath $manifestPath) { [IO.File]::Replace($pending,$manifestPath,(Join-Path $stage ('previous-'+$name))) } else { [IO.File]::Move($pending,$manifestPath) }
            $imageReceipt.ManifestReturns++;$imageReceipt.Manifests[$kind]='returned'
            _TraceImageDecision $State 'image-manifest-published' $merged.Count
        }
        }finally{$imageReceipt.ManifestMs=$manifestClock.Elapsed.TotalMilliseconds}
        _TraceImageDecision $State 'image-build-files' $count
        _TraceImageDecision $State 'image-build-warnings' $warnings.Count
        $imagePrepared=$true
        if($imageReceipt.SourceProvenance -eq 'unverified_after_archive_failure'){$warnings.Add('Rejected archives may have left staged content; the selected source does not establish exclusive image provenance.')}
        $imageReceipt.Phase='result'
        $imageResult=[pscustomobject]@{Game=$game;Images=$count;Warnings=@($warnings.ToArray());Destination=$destination;Source=$usedSource;BuildOutcome=$imageReceipt}
    } catch {
        $imagePrimary=$_;$imageReceipt.PrimaryFailure=$true
    } finally {
        $cleanupClock=[Diagnostics.Stopwatch]::StartNew()
        try{
        # Only delete this invocation's verified, generated staging folder.
        $allowed=[IO.Path]::GetFullPath($tempRoot).TrimEnd('\')+'\'
        $resolved=[IO.Path]::GetFullPath($stage)
        if (-not $resolved.StartsWith($allowed,[StringComparison]::OrdinalIgnoreCase) -or (Split-Path -Leaf $resolved) -notmatch '^[0-9a-f]{32}$') { $imageReceipt.Cleanup='refused';throw 'Refusing to clean an unexpected extraction directory.' }
        if (Test-Path -LiteralPath $resolved) { $imageReceipt.Cleanup='attempted';Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction Stop;$imageReceipt.Cleanup='returned' }
        else{$imageReceipt.Cleanup='absent_observed'}
        _TraceImageDecision $State 'image-stage-released'
        }catch{
            $imageCleanupError=$_;$imageReceipt.CleanupFailure=$true
            if($imageReceipt.Cleanup -ne 'refused'){$imageReceipt.Cleanup='unconfirmed'}
        }finally{$imageReceipt.CleanupMs=$cleanupClock.Elapsed.TotalMilliseconds}
    }
    if($imagePrimary -or $imageCleanupError){
        $failure=if($imagePrimary){$imagePrimary}else{$imageCleanupError}
        # Preserve the original ErrorRecord/exception and cancellation identity.
        # Private cleanup provenance is separate from the payload-free receipt.
        if($imagePrimary -and $imageCleanupError){try{$failure.Exception.Data['Ecc.ImageBuildCleanupError']=$imageCleanupError}catch{}}
        try{
            $detail=if($failure.ErrorDetails -and $failure.ErrorDetails.Message){$failure.ErrorDetails.Message}else{$failure.Exception.Message}
            $failure.ErrorDetails=[Management.Automation.ErrorDetails]::new($detail+(' Image install is not transactional: image-copy calls returned={0}/{1}, manifest commits returned={2}/{3}, stage cleanup={4}. Earlier writes are not rolled back; inspect the cache before retrying.' -f $imageReceipt.ImageCopyReturns,$imageReceipt.ImageCopyAttempts,$imageReceipt.ManifestReturns,$imageReceipt.ManifestAttempts,$imageReceipt.Cleanup))
        }catch{} # Optional outcome prose cannot replace the original error.
        throw $failure
    }
    $imageReceipt.Outcome='returned'
    try{[Ecc.Diagnostics]::ResultObject($__eccDiagSpan2,$imageResult)}catch{}
    return $imageResult

        } catch {
            $imageFailed=$true
            $imageReceipt.PrimaryFailure=($imageReceipt.PrimaryFailure -or -not $imageReceipt.CleanupFailure)
            $imageReceipt.Outcome=if($imageReceipt.CleanupFailure -and -not $imageReceipt.PrimaryFailure){'cleanup_incomplete'}else{'failed'}
            if($imageReceipt.PrimaryFailure -and ($_.Exception -is [OperationCanceledException] -or $_.Exception.InnerException -is [OperationCanceledException])){$imageReceipt.Outcome='cancelled'}
            try{$_.Exception.Data['Ecc.ImageBuildReceipt']=$imageReceipt}catch{}
            if($State.Cancel -or $State.Operation.IsCancellationRequested -or $_.Exception -is [OperationCanceledException] -or $_.Exception.InnerException -is [OperationCanceledException]){_TraceImageDecision $State 'image-build-cancelled'}else{_TraceImageDecision $State 'image-build-failed'}
            try{[Ecc.Diagnostics]::Error($__eccDiagSpan2, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)}catch{}
            throw
        } finally {
            $imageReceipt.EndedUtc=[datetime]::UtcNow;$imageReceipt.ElapsedMs=$imageClock.Elapsed.TotalMilliseconds
            # One safe terminal observation, independent of human Debug and its
            # queue. Elapsed includes this caller's build/cleanup, not UI paint.
            try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
                $growth=if($null -eq $imageReceipt.FailedArchiveMapGrowth){'unknown'}else{[string]$imageReceipt.FailedArchiveMapGrowth}
                [Ecc.Diagnostics]::Note(('image-build-outcome id={0} outcome={1} phase={2} stage={3} cleanup={4} primaryFailure={5} cleanupFailure={6} copiesAttempted={7} copiesReturned={8} manifestsAttempted={9} manifestsReturned={10} archivesAttempted={11} archivesFailed={12} failedArchiveMapGrowth={13} source={14} startedUtc={15:o} endedUtc={16:o} executionMs={17} thread={18}' -f $imageReceipt.Id,$imageReceipt.Outcome,$imageReceipt.Phase,$imageReceipt.Stage,$imageReceipt.Cleanup,$imageReceipt.PrimaryFailure,$imageReceipt.CleanupFailure,$imageReceipt.ImageCopyAttempts,$imageReceipt.ImageCopyReturns,$imageReceipt.ManifestAttempts,$imageReceipt.ManifestReturns,$imageReceipt.ArchiveAttempts,$imageReceipt.ArchiveFailures,$growth,$imageReceipt.SourceProvenance,$imageReceipt.StartedUtc,$imageReceipt.EndedUtc,$imageReceipt.ElapsedMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$imageReceipt.Thread))
            }}catch{}
            if($imagePrepared -and -not $imageFailed){_TraceImageDecision $State 'image-build-finished'}
            _TraceImageDecision $State 'image-build-ms' $imageClock.ElapsedMilliseconds
            try{[Ecc.Diagnostics]::End($__eccDiagSpan2)}catch{}
        }
    }

Export-ModuleMember -Function Invoke-EccGameImageBuild, Find-EccGameImageSource
