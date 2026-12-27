# Loaded only by the local game worker. Catalog IDs and release metadata are
# resolved again on Apply. Browser-supplied paths, manifests and URLs are never used.
. "$PSScriptRoot\MinecraftInventory.ps1"
function Assert-ModJob($Policy){
    if($Policy.Cancelled -and (& $Policy.Cancelled)){throw [OperationCanceledException]::new()}
}
function Get-ModNumber($Value){
    $number=0
    if("$Value" -notmatch '\A[1-9][0-9]{0,9}\z' -or ![int]::TryParse("$Value",[ref]$number)){
        Refuse 'Choose a valid CurseForge project and release.'
    }
    return "$number"
}
function Get-ModText($Value,[int]$Limit=180){
    $plain=([string]$Value -replace '[\x00-\x1f]',' ').Trim()
    $plain.Substring(0,[Math]::Min($Limit,$plain.Length))
}
function Read-ModApi($Context,[string]$Route){
    Assert-ModJob $Context.Policy
    if($Context.Cache.ContainsKey($Route)){return $Context.Cache[$Route]}
    if($Context.Cache.Count -ge 300){Refuse 'Too many provider requests. Review a smaller batch.'}
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        if($Context.Policy.ApiFixture -is [scriptblock]){
            $value=& $Context.Policy.ApiFixture $Route
        }else{
            $key=$Context.Policy.Api.ApiKey
            if(!$key){Refuse 'Configure CurseForge access before browsing.'}
            $response=Invoke-WebRequest -Uri ("https://api.curseforge.com/v1/"+$Route) -Headers @{'x-api-key'=$key;Accept='application/json'} -UseBasicParsing -MaximumRedirection 0 -TimeoutSec 25 -ErrorAction Stop
            if($response.StatusCode -ne 200 -or $response.RawContentLength -gt 8MB){Refuse 'Unexpected catalog response. Try a narrower search.'}
            $value=$response.Content | ConvertFrom-Json -ErrorAction Stop
        }
        if($null -eq $value.data){Refuse 'CurseForge did not return the requested data. Check distribution permissions.'}
        $Context.Cache[$Route]=$value
        $failed=$false
        return $value
    }catch [IO.InvalidDataException]{throw}
    catch [OperationCanceledException]{throw}
    catch{
        switch([int]$_.Exception.Response.StatusCode){
            401 {Refuse 'CurseForge rejected the API key.'}
            403 {Refuse 'CurseForge denied access to this resource.'}
            429 {Refuse 'CurseForge rate limit reached. Retry later.'}
            default {Refuse 'CurseForge unavailable. Check network access and the project ID.'}
        }
    }finally{if($script:eccWork){Complete-EccSpan 'Read-ModApi' $timer $failed}}
}
function Get-ModProject($Context,$Id){
    $number=Get-ModNumber $Id
    $project=(Read-ModApi $Context "mods/$number").data
    if("$($project.id)" -ne $number -or $project.gameId -ne $Context.GameId -or $project.classId -notin $Context.Classes){
        Refuse 'Project does not match this game or the selected project type.'
    }
    return $project
}
function Get-ModSide($Tags){
    if('Server' -in $Tags){if('Client' -in $Tags){return 'Both'};return 'Server'}
    if('Client' -in $Tags){return 'Client'}
    return 'Unknown'
}
function Get-ModLoaders($Tags){
    foreach($loader in 'Forge','NeoForge','Fabric','Quilt'){if($loader -in $Tags){$loader}}
}
function Get-ModFilter($Context){
    if(!$Context.Version -or $Context.Packs){return ''}
    if($Context.Version.Length -gt 100){Refuse 'Choose a shorter game version.'}
    $filter='&gameVersion='+[uri]::EscapeDataString($Context.Version)
    if($Context.Game -eq 'Minecraft' -and $Context.Loader){
        $kind=@{Forge=1;Fabric=4;Quilt=5;NeoForge=6}[$Context.Loader]
        if(!$kind){Refuse 'Choose a supported Minecraft loader.'}
        $filter+="&modLoaderType=$kind"
    }
    return $filter
}
function Find-ModProjects($Context,$InputData){
    $query=([string]$InputData.query).Trim()
    $page=[int]$InputData.page
    if(!$page){$page=1}
    if($page -lt 1 -or $page -gt 200 -or $query.Length -gt 256){Refuse 'Choose a shorter search or a valid page.'}
    $offset=($page-1)*25
    $more=$false
    if($query -match '^[0-9]+$'){
        $rows=@(Get-ModProject $Context $query)
    }else{
        $filter='searchFilter='+[uri]::EscapeDataString($query)
        if($query -match '://'){
            if($query -notmatch '\Ahttps://(?:www\.)?curseforge\.com/(minecraft|hytale)/(mc-mods|server-mods|mods|modpacks|packs)/([a-z0-9_-]+)(?:/files(?:/[0-9]+)?)?/?\z' -or $Matches[1] -ne $Context.Game){
                Refuse 'Paste a CurseForge project URL for this game or use its numeric project ID.'
            }
            $filter='slug='+$Matches[3]
        }
        $filter+=Get-ModFilter $Context
        if($InputData.categoryId){$filter+='&categoryId='+(Get-ModNumber $InputData.categoryId)}
        $response=Read-ModApi $Context "mods/search?gameId=$($Context.GameId)&classId=$($Context.Classes[0])&$filter&sortField=2&sortOrder=desc&pageSize=25&index=$offset"
        $rows=@($response.data)
        $more=$offset+$rows.Count -lt $response.pagination.totalCount -and $rows.Count -gt 0
    }
    $categories=@{}
    $items=@(foreach($row in $rows){
        if($row.gameId -ne $Context.GameId -or $row.classId -notin $Context.Classes){continue}
        $thumbnail=[string]$row.logo.thumbnailUrl
        if(!$thumbnail){$thumbnail=[string]$row.logo.url}
        if($thumbnail.Length -gt 600 -or $thumbnail -cnotmatch '\Ahttps://(?:media|mediafilez)\.forgecdn\.net/avatars/[a-zA-Z0-9_./%-]+\.(?:png|jpe?g|webp)\z' -or
           $thumbnail -match '\.\.|%2[eEfF]|%5[cC]'){$thumbnail=''}
        $source=[string]$row.links.websiteUrl
        if($source -notmatch '\Ahttps://www\.curseforge\.com/(minecraft|hytale)/(mc-mods|server-mods|mods|modpacks|packs)/[a-z0-9_-]{1,160}/?\z' -or
           $Matches[1] -ne $Context.Game){$source=''}
        $tags=@($row.latestFiles | ForEach-Object {$_.gameVersions} | Where-Object {$_} | Sort-Object -Unique)
        foreach($category in $row.categories){
            if($category.id -gt 0 -and $category.name -and (!$category.gameId -or $category.gameId -eq $Context.GameId)){
                $categories["$($category.id)"]=@{id="$($category.id)";name=(Get-ModText $category.name 100)}
            }
        }
        @{id=(Get-ModNumber $row.id);name=(Get-ModText $row.name);summary=(Get-ModText $row.summary 750)
          author=(Get-ModText ($row.authors | Select-Object -First 1).name);category=(Get-ModText ($row.categories | Select-Object -First 1).name)
          thumbnail=$thumbnail;source=$source;loaders=@(Get-ModLoaders $tags)
          gameVersions=@($tags|Where-Object {$_ -notin 'Client','Server','Forge','Fabric','NeoForge','Quilt'}|Select-Object -First 36|ForEach-Object {Get-ModText $_ 90})
          side=(Get-ModSide ($row.latestFiles | Select-Object -First 1).gameVersions)
          downloads=[long]$row.downloadCount}
    })
    @{items=$items;categories=@($categories.Values | Sort-Object {$_.name});more=$more;message='Read CurseForge project listings.'}
}
function Get-ModReleases($Context,$Project){
    $number=Get-ModNumber $Project.id
    $offset=0
    $filter=Get-ModFilter $Context
    do{
        $page=Read-ModApi $Context "mods/$number/files?pageSize=50&index=$offset$filter"
        foreach($file in $page.data){
            if($file.gameId -ne $Context.GameId -or $file.modId -ne $Project.id){Refuse 'Unexpected release identity.'}
            if($Context.Packs){
                if($file.isServerPack -ne $true -and !$file.serverPackFileId){continue}
            }elseif($file.isServerPack -or $file.fileName -notmatch '\.jar\z'){continue}
            if(!$Context.Packs -and (($Context.Version -and $Context.Version -notin $file.gameVersions) -or
                ($Context.Game -eq 'Minecraft' -and $Context.Loader -and $Context.Loader -notin $file.gameVersions))){continue}
            $file
        }
        $offset+=@($page.data).Count
        if(!$page.data -or $offset -ge 500){break}
    }while($offset -lt $page.pagination.totalCount)
}
function Compare-EccPackReleases($Layout,$Project,$Releases,$Rows){
    # Only compare publication dates within the publisher's recorded project.
    # A client release and its paired server ZIP represent the same release.
    if(!$Layout.packProjectId -or !$Layout.packFileId){return 'No saved CurseForge release ID. Compare project and version labels manually.'}
    if($Layout.packConflict){return 'The pack manifest and saved CurseForge instance disagree. Confirm the installed release manually.'}
    if("$($Project.id)" -ne $Layout.packProjectId){return 'Different CurseForge project. This list cannot establish an update.'}
    $installed=@($Releases | Where-Object {"$($_.id)" -eq $Layout.packFileId})
    if($installed.Count -ne 1){return 'Recorded release missing or ambiguous in the returned files. Check the publisher listing.'}
    $known=$installed[0]
    $baseline=[DateTimeOffset]::MinValue
    $dated=[DateTimeOffset]::TryParse([string]$known.fileDate,[ref]$baseline)
    $archive=if($known.isServerPack){"$($known.id)"}else{"$($known.serverPackFileId)"}
    $newer=$false
    for($i=0;$i -lt $Releases.Count;$i++){
        $release=$Releases[$i]
        $row=$Rows[$i]
        $target=if($release.isServerPack){"$($release.id)"}else{"$($release.serverPackFileId)"}
        if($target -eq $archive){$row.comparison='Recorded release';continue}
        $stamp=[DateTimeOffset]::MinValue
        if(!$dated -or ![DateTimeOffset]::TryParse([string]$release.fileDate,[ref]$stamp)){continue}
        if($stamp -gt $baseline -and $release.releaseType -eq 1 -and $row.available){
            $row.comparison='Newer release'
            $newer=$true
        }
    }
    if($newer){return 'Newer stable release listed. Verify the server archive, game version and loader before installation.'}
    return 'Recorded file found. No newer downloadable stable release confirmed in these results.'
}
function Test-ModManualJar($Context,$Project,$File){
    if($Context.Packs -or $Project.allowModDistribution -ne $false -or $File.isAvailable -ne $true -or
       $File.isEarlyAccessContent -or $File.isServerPack -or $File.fileName -notmatch '^[^\\/]+\.jar\z' -or
       $File.fileLength -le 0 -or $File.fileLength -gt 1GB -or (Get-ModSide $File.gameVersions) -eq 'Client'){return $false}
    return @($File.hashes|Where-Object {$_.algo -eq 1 -and $_.value -match '\A[a-f0-9]{40}\z'}).Count -eq 1
}
function Get-ModRelease($Context,$Project,[string]$FileId){
    $number=Get-ModNumber $Project.id
    if(!$FileId){
        if($Context.Packs){Refuse 'Choose a specific server pack release.'}
        $latest=Get-ModReleases $Context $Project | Where-Object {
            $_.isAvailable -eq $true -and !$_.isEarlyAccessContent -and $_.releaseType -eq 1 -and (Get-ModSide $_.gameVersions) -ne 'Client' -and $Context.Version -in $_.gameVersions -and
            ($Context.Game -eq 'Hytale' -or $Context.Loader -in $_.gameVersions)
        } | Sort-Object {[datetimeoffset]$_.fileDate}, {[int]$_.id} -Descending | Select-Object -First 1
        if(!$latest){Refuse 'No compatible stable file found for the selected version and loader.'}
        $FileId=Get-ModNumber $latest.id
    }
    $fileId=Get-ModNumber $FileId
    for($pass=0;$pass -lt 2;$pass++){
        $file=(Read-ModApi $Context "mods/$number/files/$fileId").data
        if($file.gameId -ne $Context.GameId -or "$($file.modId)" -ne $number -or "$($file.id)" -ne $fileId){Refuse 'Release belongs to another project or game.'}
        if(!$Context.Packs -or $file.isServerPack -eq $true){break}
        if(!$file.serverPackFileId){Refuse 'No publisher-designated server pack exists for this release. A client pack cannot be used.'}
        $fileId=Get-ModNumber $file.serverPackFileId
    }
    if($number -eq $Context.ManualProject){
        if(!(Test-ModManualJar $Context $Project $file)){Refuse 'Choose a published, compatible JAR with a verifiable checksum for manual import.'}
    }elseif(($Project.allowModDistribution -eq $false -and $Context.Installed[$number].FileId -ne "$($file.id)") -or $file.isAvailable -ne $true -or $file.isEarlyAccessContent -eq $true){
        Refuse 'Publisher download unavailable. Check the release on CurseForge.'
    }
    $name=Resolve-EccModRelativePath $file.fileName
    if($name.Contains('\') -or $file.fileLength -le 0 -or $file.fileLength -gt 1GB){Refuse 'Unsupported release name or size. Select a single package up to 1 GiB.'}
    if($Context.Packs){
        if($file.isServerPack -ne $true -or $name -notmatch '\.zip\z'){Refuse 'Select an explicitly identified server ZIP.'}
    }elseif($file.isServerPack -or $name -notmatch '\.jar\z' -or $Context.Version -notin $file.gameVersions -or
        ($Context.Game -eq 'Minecraft' -and $Context.Loader -notin $file.gameVersions) -or
        'Client' -in $file.gameVersions -and 'Server' -notin $file.gameVersions){
        Refuse 'Incompatible server file, game version or loader. Check the release requirements.'
    }
    $hashes=@($file.hashes|Where-Object {$_.algo -eq 1 -and $_.value -match '\A[a-f0-9]{40}\z'})
    if($hashes.Count -ne 1){Refuse 'Missing or ambiguous CurseForge SHA-1. No file installed.'}
    return $file
}

function Get-ModFingerprint([string]$Text){
    $hash=[Security.Cryptography.SHA256]::Create()
    try{[BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))).Replace('-','')}
    finally{$hash.Dispose()}
}
function Resolve-ModDependency($Context,[string]$Id){
    Assert-ModJob $Context.Policy
    if($Context.Stack.ContainsKey($Id)){Refuse 'Circular mod dependency. Review the affected projects.'}
    if($Context.Stack.Count -ge 48 -or $Context.Chosen.Count -ge 128){Refuse 'Dependency graph too large. Review a smaller batch.'}
    if($Context.Chosen.ContainsKey($Id)){return}
    $Context.Stack[$Id]=$true
    $project=Get-ModProject $Context $Id
    $existing=$Context.Installed[$Id]
    if($existing.State -eq 'Disabled'){Refuse 'A required or selected project is disabled. Enable it and review the plan again.'}
    $release=$Context.Roots[$Id]
    if(!$Context.Roots.Contains($Id) -and $existing){$release=$existing.FileId}
    $file=Get-ModRelease $Context $project $release
    if($existing -and !$release -and $existing.FileId -ne "$($file.id)"){
        # An installed beta can be newer than the latest stable release.
        $previous=(Read-ModApi $Context "mods/$Id/files/$($existing.FileId)").data
        if("$($previous.id)" -ne $existing.FileId -or "$($previous.modId)" -ne $Id -or $previous.gameId -ne $Context.GameId -or
           !$previous.fileDate -or !$file.fileDate -or [datetimeoffset]$file.fileDate -lt [datetimeoffset]$previous.fileDate){
            Refuse 'The latest stable file may be older than the installed release. Select a specific version manually.'
        }
    }
    $Context.Chosen[$Id]=$file
    $required=[Collections.Generic.List[string]]::new()
    foreach($edge in $file.dependencies){
        $dependency=Get-ModNumber $edge.modId
        switch([int]$edge.relationType){
            2 {
                if(!$Context.Optional.ContainsKey($dependency)){
                    $label=Get-ModText (Get-ModProject $Context $dependency).name
                    $Context.Optional[$dependency]=@{projectId=$dependency;name=$label}
                }
                if($dependency -in $Context.Selection){Resolve-ModDependency $Context $dependency}
            }
            3 {
                if($Context.Packs){Refuse 'This pack requires additional projects. Use the publisher installation instructions.'}
                $required.Add($dependency)
                Resolve-ModDependency $Context $dependency
            }
            5 {$Context.Conflicts[$dependency]=$true}
            {$_ -in 1,4,6} {}
            default {Refuse 'Unknown dependency relationship. Review the release manually.'}
        }
    }
    $Context.Stack.Remove($Id)
    if($Context.Packs){
        $target=Get-EccModTarget $Context.Policy.EccRoot $Context.Folder $Context.Kind $Id
        if([IO.Directory]::Exists($target) -or [IO.File]::Exists($target)){Refuse 'This server pack already has a folder. ECC will not merge or replace it.'}
    }else{
        $name=$file.fileName
        $target=LocalPath "$($Context.Folder)\mods\$name"
        if($Context.Game -eq 'Hytale' -and [IO.File]::Exists((LocalPath "$($Context.Folder)\mods_disabled\$name"))){
            Refuse 'A disabled Hytale mod already uses this filename. Review the disabled copy first.'
        }
        if($existing){
            $old=Assert-EccModFile $Context.Kind $existing.Path
            $oldFile=LocalPath "$($Context.Folder)\mods\$old"
            if(![IO.File]::Exists($oldFile) -or (Get-EccModHash $oldFile) -ne $existing.Sha256){Refuse 'Managed JAR is missing, disabled or changed. Review it before updating.'}
            if($existing.FileId -eq "$($file.id)"){return}
            if($old -eq $name){$Context.Expected[$old]=$existing.Sha256}
            else{$Context.Remove[$old]=$existing.Sha256}
        }
        if($Context.Names.ContainsKey($name) -or [IO.Directory]::Exists($target) -or
           ([IO.File]::Exists($target) -and !$Context.Expected.ContainsKey($name)) -or [IO.File]::Exists("$target.disabled")){
            Refuse 'An existing file or another project uses this name. No automatic overwrite.'
        }
        $Context.Names[$name]=$true
    }
    $action=if($existing){'update'}else{'install'}
    $manual=$Id -eq $Context.ManualProject
    $change=[ordered]@{projectId=$Id;fileId="$($file.id)";name=(Get-ModText $project.name)
        version=(Get-ModText $file.displayName);action=$action;path=$file.fileName;bytes=[long]$file.fileLength
        manual=$manual;priorFileId=[string]$existing.FileId
        addedRequired=@($required | Where-Object {$_ -notin $existing.Required})
        removedRequired=@($existing.Required | Where-Object {$_ -and $_ -notin $required})
        sha1=($file.hashes|Where-Object algo -eq 1|Select-Object -First 1).value;required=$required.ToArray()}
    if($manual){
        # Pin the selected bytes into the plan. Do not write a staging file until confirmation.
        $change.localHash=Save-ModTransfer $Context $change ''
        Assert-ModJar $Context.Policy.ManualJar $Context
    }
    $Context.Changes.Add($change)
}
function Get-ModReleaseNotes($Context,$Change){
    try{
        $notes=(Read-ModApi $Context "mods/$($Change.projectId)/files/$($Change.fileId)/changelog").data
        if($notes -isnot [string]){return ''}
        $notes=$notes.Substring(0,[Math]::Min($notes.Length,32768))
        # Render only a bounded plain-text excerpt, never provider markup.
        $notes=[regex]::Replace($notes,'(?is)<(script|style)\b[^>]*>.*?</\1\s*>',' ',[Text.RegularExpressions.RegexOptions]::None,[TimeSpan]::FromMilliseconds(75))
        $notes=[regex]::Replace($notes,'<[^<>]*>',' ')
        return Get-ModText ([Net.WebUtility]::HtmlDecode($notes) -replace '\s+',' ') 1800
    }catch [OperationCanceledException]{throw}
    catch{return ''}
}
function New-ModPlan($Context,$InputData){
    Assert-MinecraftLayout $Context
    $roots=$Context.Roots
    if(!$InputData.targets -or @($InputData.targets).Count -gt 64 -or ($Context.Packs -and @($InputData.targets).Count -ne 1)){
        Refuse 'Select one pack or up to 64 mod projects.'
    }
    if(!$Context.Packs -and (!$Context.Version -or $Context.Version.Length -gt 100 -or
       ($Context.Game -eq 'Minecraft' -and $Context.Loader -notin 'Forge','NeoForge','Fabric','Quilt'))){Refuse 'Select the exact game version and mod loader.'}
    foreach($entry in $InputData.targets){
        $id=Get-ModNumber $entry.projectId
        if($roots.Contains($id)){Refuse 'Duplicate mod project.'}
        $roots[$id]=[string]$entry.fileId
    }
    if($InputData.manual -is [bool] -and $InputData.manual){
        if($Context.Packs -or $roots.Count -ne 1 -or !$roots[$id] -or $Context.Policy.ManualJar -notmatch '\.jar\z'){
            Refuse 'Choose one local JAR for one specific release.'
        }
        $Context.ManualProject=$id
    }
    $destination=if($Context.Packs){"ECC-ServerPacks\$id"}else{'mods'}
    $receipts=@(Get-EccModHistory -EccRoot $Context.Policy.EccRoot -GameRoot $Context.Folder -Prefix $Context.Policy.Prefix -Revision $Context.Policy.Revision)
    $seen=@{}
    foreach($receipt in $receipts){
        if($receipt.Status -eq 'Interrupted'){Refuse 'Finish recovery in Downloads before installing mods.'}
        if($receipt.Status -ne 'Installed' -or $receipt.Kind -ne $Context.Kind){continue}
        foreach($item in $receipt.Packages){
            $key=[string]$item.ProjectId
            if(!$key -or $seen.ContainsKey($key)){continue}
            $seen[$key]=$true
            if($item.State -ne 'Removed'){$Context.Installed[$key]=$item}
        }
    }
    foreach($key in $roots.Keys){Resolve-ModDependency $Context $key}
    if($Context.ManualProject -and !($Context.Changes | Where-Object { $_.manual })){
        Refuse 'The selected release is already installed.'
    }
    foreach($key in $Context.Conflicts.Keys){
        if($Context.Chosen.ContainsKey($key) -or ($Context.Installed.ContainsKey($key) -and $Context.Installed[$key].State -ne 'Disabled')){Refuse 'A selected release conflicts with a managed mod.'}
    }
    foreach($key in $Context.Installed.Keys){
        if($Context.Packs -or $Context.Chosen.ContainsKey($key)){continue}
        $old=$Context.Installed[$key]
        if($old.State -eq 'Disabled'){continue}
        $current=(Read-ModApi $Context "mods/$key/files/$($old.FileId)").data
        if("$($current.id)" -ne "$($old.FileId)" -or "$($current.modId)" -ne $key -or $current.gameId -ne $Context.GameId){Refuse 'Could not verify installed mod conflicts.'}
        foreach($edge in $current.dependencies){
            if($edge.relationType -eq 5 -and $Context.Chosen.ContainsKey("$($edge.modId)")){Refuse 'An installed mod conflicts with this selection.'}
        }
    }
    $identity=[ordered]@{game=$Context.Kind;prefix=$Context.Policy.Prefix;revision=$Context.Policy.Revision
        version=$Context.Version;loader=$Context.Loader;changes=$Context.Changes.ToArray();history=@($receipts|ForEach-Object {"$($_.Id)/$($_.Status)"})}
    $token=Get-ModFingerprint (ConvertTo-Json -InputObject $identity -Depth 6 -Compress)
    # Notes are advisory. Their availability cannot invalidate a confirmed release or authorize a new one.
    if($InputData.op -eq 'Plan'){
        $budget=8
        foreach($change in $Context.Changes){
            if($change.action -ne 'update' -or !$roots.Contains($change.projectId) -or !$budget){continue}
            $change.changelog=Get-ModReleaseNotes $Context $change
            $budget--
        }
    }
    @{ok=$Context.Changes.Count -gt 0;changes=$Context.Changes.ToArray();optional=@($Context.Optional.Values)
      issues=@(if(!$Context.Changes.Count){'All selected releases are already installed.'});destination=$destination;token=$token}
}

function Resolve-ModDownloadUri([string]$Url){
    $uri=$null
    if(![uri]::TryCreate($Url,[UriKind]::Absolute,[ref]$uri) -or $uri.Scheme -ne 'https' -or !$uri.IsDefaultPort -or
       $uri.UserInfo -or $uri.Host -notmatch '\A(?:edge|mediafilez|media|mediafiles)\.forgecdn\.net\z'){
        Refuse 'No approved CurseForge CDN location. Check the publisher download instructions.'
    }
    $uri
}
function Save-ModTransfer($Context,$Change,[string]$Target){
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $response=$stream=$output=$null
    $sha1=[Security.Cryptography.SHA1]::Create()
    $sha256=[Security.Cryptography.SHA256]::Create()
    try{
        $file=$Context.Chosen[$Change.projectId]
        if($Target -and [IO.DriveInfo]::new($Target.Substring(0,1)).AvailableFreeSpace -lt $Change.bytes+4096){Refuse 'Insufficient download space.'}
        if($Change.manual){
            $stream=[IO.File]::Open((LocalPath $Context.Policy.ManualJar),'Open','Read','Read')
            [Ecc.ModStageIO]::EnsureRegular($stream)
            if($stream.Length -ne $Change.bytes){Refuse 'The local JAR size differs from the selected release. Choose the exact publisher file.'}
        }else{
            $url=[string]$file.downloadUrl
            if(!$url){$url=[string](Read-ModApi $Context "mods/$($Change.projectId)/files/$($Change.fileId)/download-url").data}
            $uri=Resolve-ModDownloadUri $url
        }
        if(!$Change.manual -and $Context.Policy.DownloadFixture -is [scriptblock]){
            $stream=& $Context.Policy.DownloadFixture $file
        }elseif(!$Change.manual){
            # Edge downloads may redirect to a different CDN host. Revalidate
            # every hop and never attach the catalog API key to a file request.
            for($hop=0;$hop -le 3;$hop++){
                Assert-ModJob $Context.Policy
                $http=[Net.HttpWebRequest]::CreateHttp($uri)
                $http.AllowAutoRedirect=$false
                $http.Timeout=30000
                $http.ReadWriteTimeout=30000
                $http.UserAgent='EtheriumCommandCenter/1.5'
                $response=$http.GetResponse()
                if([int]$response.StatusCode -notin 301,302,303,307,308 -or $hop -eq 3){break}
                $uri=Resolve-ModDownloadUri $response.Headers['Location']
                $response.Dispose()
                $response=$null
            }
            if([int]$response.StatusCode -ne 200 -or ($response.ContentLength -ge 0 -and $response.ContentLength -ne $Change.bytes)){
                Refuse 'Unexpected download length or redirect. No installation attempted.'
            }
            $stream=$response.GetResponseStream()
        }
        $buffer=[byte[]]::new(131072)
        if($Target){$output=[IO.File]::Open((LocalPath $Target),'CreateNew','Write','None')}
        $copied=0L
        $next=0
        while(($n=$stream.Read($buffer,0,$buffer.Length)) -gt 0){
            Assert-ModJob $Context.Policy
            $copied+=$n
            if($copied -gt $Change.bytes){Refuse 'Oversized transfer. No installation attempted.'}
            $null=$sha1.TransformBlock($buffer,0,$n,$null,0)
            $null=$sha256.TransformBlock($buffer,0,$n,$null,0)
            if($output){$output.Write($buffer,0,$n)}
            if($Context.Policy.Progress -and $watch.ElapsedMilliseconds -ge $next){
                $null=& $Context.Policy.Progress 'Staging bytes' $copied $Change.bytes
                $next=$watch.ElapsedMilliseconds+400
            }
        }
        $null=$sha1.TransformFinalBlock($buffer,0,0)
        $null=$sha256.TransformFinalBlock($buffer,0,0)
        if($copied -ne $Change.bytes -or [BitConverter]::ToString($sha1.Hash).Replace('-','') -ne $Change.sha1){
            Refuse 'Incomplete transfer or checksum mismatch. Existing mods were kept.'
        }
        $digest=[BitConverter]::ToString($sha256.Hash).Replace('-','')
        if($Change.manual -and $Target -and $digest -cne $Change.localHash){Refuse 'The local JAR changed after review. Select it again.'}
        $failed=$false
        $digest
    }catch [OperationCanceledException]{throw}
    catch [IO.InvalidDataException]{throw}
    catch{
        if($Change.manual){Refuse 'ECC could not read the selected JAR. Check file permissions and choose it again.'}
        Refuse 'CurseForge transfer failed. Check access, storage and connectivity. Existing mods were kept.'
    }
    finally{
        foreach($resource in $output,$stream,$response,$sha256,$sha1){if($resource){$resource.Dispose()}}
        if($script:eccWork){
            $span=if($Change.manual){'Verify-LocalModJar'}else{'Save-ModTransfer'}
            Complete-EccSpan $span $watch $failed
        }
    }
}
function Assert-ModJar($Path,$Context){
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $stream=$zip=$null
    try{
        Add-Type -AssemblyName System.IO.Compression
        $stream=[IO.File]::OpenRead((LocalPath $Path))
        [Ecc.ModStageIO]::EnsureRegular($stream)
        $crcs=[Ecc.ModStageIO]::JarDirectoryCrcs($stream)
        $zip=[IO.Compression.ZipArchive]::new($stream,'Read',$true)
        if($zip.Entries.Count -ne $crcs.Length){Refuse 'Invalid mod JAR.'}
        $manifest=switch($Context.Loader){
            Fabric {'fabric.mod.json'}
            Quilt {'quilt.mod.json';'fabric.mod.json'}
            Forge {'META-INF/mods.toml';'mcmod.info'}
            NeoForge {'META-INF/neoforge.mods.toml';'META-INF/mods.toml'}
            Hytale {'manifest.json'}
        }
        $entry=$null
        foreach($candidate in $manifest){$entry=$zip.GetEntry($candidate);if($entry){break}}
        if(!$entry -or $entry.Length -le 0 -or $entry.Length -gt 1MB){Refuse 'Missing or oversized loader manifest. Check the server release.'}
        $source=$entry.Open()
        try{$text=[Ecc.ModStageIO]::ReadDescriptor($source,$entry.Length,$crcs[$zip.Entries.IndexOf($entry)])}finally{$source.Dispose()}
        if([string]::IsNullOrWhiteSpace($text)){Refuse 'The loader manifest is empty.'}
        if($entry.Name.EndsWith('.json')){
            if(!$text.TrimStart().StartsWith('{')){Refuse 'The loader manifest must contain a JSON object.'}
            try{$metadata=ConvertFrom-Json -InputObject $text -ErrorAction Stop}
            catch{Refuse 'The loader manifest contains invalid JSON. Select another release.'}
            if($metadata.environment -eq 'client' -or $metadata.minecraft.environment -eq 'client'){
                Refuse 'This mod declares a client-only environment.'
            }
            $identity=switch($entry.Name){
                'manifest.json' {$metadata.Group;$metadata.Name;$metadata.Version}
                'fabric.mod.json' {$metadata.id;$metadata.version}
                'quilt.mod.json' {$metadata.quilt_loader.id;$metadata.quilt_loader.version}
            }
            $expected=if($entry.Name -eq 'manifest.json'){3}else{2}
            if(@($identity).Count -ne $expected -or @($identity | Where-Object {$_ -isnot [string] -or [string]::IsNullOrWhiteSpace($_)}).Count){
                Refuse 'The loader manifest is missing a valid mod identity or version.'
            }
        }
        $failed=$false
    }catch [IO.InvalidDataException]{throw}
    catch{Refuse 'Could not verify the mod archive or descriptor checksum. Select another release.'}
    finally{
        if($zip){$zip.Dispose()}
        if($stream){$stream.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Assert-ModJar' $clock $failed}
    }
}
function Assert-ModInstallState($Context){
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        Assert-MinecraftLayout $Context
        if(!$Context.Packs){
            # The transfer can outlive a manual change to a previously verified dependency.
            foreach($id in $Context.Chosen.Keys){
                Assert-ModJob $Context.Policy
                $file=$Context.Chosen[$id]
                $name=$file.fileName
                $disabled=if($Context.Game -eq 'Hytale'){"mods_disabled\$name"}else{"mods\$name.disabled"}
                if([IO.File]::Exists((LocalPath "$($Context.Folder)\$disabled"))){
                    Refuse 'A disabled copy appeared during download. Refresh installed mods and review the changes.'
                }
                $existing=$Context.Installed[$id]
                if(!$existing -or $existing.FileId -ne "$($file.id)"){continue}
                $old=Assert-EccModFile $Context.Kind $existing.Path
                $path=LocalPath "$($Context.Folder)\mods\$old"
                if(![IO.File]::Exists($path) -or (Get-EccModHash $path) -ne $existing.Sha256){
                    Refuse 'A required installed mod changed during download. Review the dependencies again.'
                }
            }
        }
        $failed=$false
    }finally{if($script:eccWork){Complete-EccSpan 'Assert-ModInstallState' $clock $failed}}
}
function Install-ModPlan($Context,$Plan){
    $policy=$Context.Policy
    Assert-EccModLease $policy.CanApply
    $stages=[Collections.Generic.List[object]]::new()
    $root=LocalPath "$($policy.EccRoot)\Requirements\Downloads\ModStaging"
    $null=[IO.Directory]::CreateDirectory($root)
    $job=Resolve-EccModStageRoot $policy.EccRoot "$root\$([guid]::NewGuid().ToString('N'))"
    [Ecc.ModStageIO]::Reserve($job)
    try{
        foreach($change in $Plan.changes){
            Assert-ModJob $policy
            if($policy.Progress){$null=& $policy.Progress 'Downloading files' $stages.Count $Plan.changes.Count}
            $temp="$job\$($change.fileId).part"
            $hash=Save-ModTransfer $Context $change $temp
            $location="$root\$([guid]::NewGuid().ToString('N'))"
            $params=@{EccRoot=$policy.EccRoot;StageRoot=$location;Source=$temp;Sha256=$hash;ExpectedBytes=$change.bytes;Cancelled=$policy.Cancelled}
            if($Context.Packs){$params.Kind='Zip'}
            else{
                Assert-ModJar $temp $Context
                $params.Kind='File'
                $params.RelativePath=$change.path
            }
            $staged=Invoke-EccModStage @params
            $stages.Add($staged)
            $staged|Add-Member -NotePropertyMembers @{ProjectId=$change.projectId;FileId=$change.fileId;Name=$change.name;Required=$change.required}
            if($Context.Packs -and ($staged.Files.RelativePath -match '^(?:[^\\]+\\)?(?:manifest\.json$|overrides\\|\.minecraft\\|instance\.cfg$)')){
                Refuse 'This archive has a client pack layout. No server folder was created.'
            }
            [IO.File]::Delete((LocalPath $temp))
        }
        $argsTx=@{GameRoot=$Context.Folder;Kind=$Context.Kind;Stage=$stages.ToArray();Expected=$Context.Expected;RemoveExpected=$Context.Remove
            EccRoot=$policy.EccRoot;Prefix=$policy.Prefix;Revision=$policy.Revision;CanApply=$policy.CanApply;Cancelled=$policy.Cancelled}
        if($Context.Packs){$argsTx.PackId=$Plan.changes[0].projectId}
        if($policy.Progress){
            $last=[Diagnostics.Stopwatch]::StartNew()
            $argsTx.Progress={param($n,$total) if($n -eq 1 -or $n -eq $total -or $last.ElapsedMilliseconds -gt 300){
                $null=& $policy.Progress 'Preparing files' $n $total
                $last.Restart()
            }}
        }
        Assert-ModInstallState $Context
        $tx=Invoke-EccModTransaction @argsTx
        $message=if($Context.Packs){"Server pack installed in $($Plan.destination). Review its setup instructions before using it. No scripts ran and the active profile was not replaced."}
        else{"Installed $($Plan.changes.Count) verified releases. Start the server to load them."}
        @{transactionId=$tx.Id;message=$message;restartRequired=$true}
    }finally{
        foreach($path in @($stages|ForEach-Object {$_.StageRoot})+@($job)){
            try{Remove-EccModStage $policy.EccRoot $path}
            catch{Complete-EccSpan 'Remove-EccModStage' ([Diagnostics.Stopwatch]::StartNew()) $true}
        }
    }
}

function Invoke-ModHistoryAction($InputData,$Policy,$Game,$Folder,$SavedProfile){
    $scopes=@{}
    if($Game -eq 'SPT'){
        $roots=Get-EccSptRoots $SavedProfile
        $scopes.SptServer=$roots.ServerRoot
        if($roots.ClientRoot){$scopes.SptClient=$roots.ClientRoot}
    }else{
        $scopes[$Game]=$Folder
        $scopes[$Game+'Pack']=$Folder
    }
    $entries=@(foreach($kind in $scopes.Keys){
        Get-EccModHistory -EccRoot $Policy.EccRoot -GameRoot $scopes[$kind] -Kind $kind -Prefix $Policy.Prefix -Revision $Policy.Revision
    })
    $entries=@($entries|Sort-Object CreatedUtc -Descending)
    $active=@{}
    foreach($entry in $entries){
        if($entry.Status -ne 'Installed'){continue}
        foreach($package in $entry.Packages){
            $key="$($entry.Kind)/$($package.ProjectId)"
            if($active.ContainsKey($key)){$entry.CanRestore=$false}else{$active[$key]=$package}
        }
    }
    foreach($entry in $entries){
        if($entry.Kind -notin 'Minecraft','Hytale','SptServer','SptClient' -or $entry.Status -ne 'Installed'){continue}
        $projects=@($entry.Packages | ForEach-Object {$_.ProjectId})
        foreach($package in $active.Values){
            if($package.ProjectId -in $projects -or $package.State -in 'Disabled','Removed'){continue}
            foreach($dependency in $package.Required){if($dependency -in $projects){$entry.CanRestore=$false}}
        }
    }
    if($InputData.op -eq 'History'){
        return @{history=@($entries|Select-Object Id,Kind,PackId,CreatedUtc,Files,Packages,Status,CanRestore,RestartRequired);message='Checked local mod recovery history.'}
    }
    if($InputData.op -eq 'Manage'){
        if($Game -ne 'Minecraft' -or $InputData.action -cnotin 'Enable','Disable','Uninstall'){Refuse 'Select an installed Minecraft mod and a supported action.'}
        $id=Get-ModNumber $InputData.projectId
        $release=Get-ModNumber $InputData.fileId
        $package=$active["Minecraft/$id"]
        if(!$package -or $package.FileId -ne $release -or $package.State -eq 'Removed'){Refuse 'Managed release changed. Refresh the mod inventory.'}
        $layout=Get-MinecraftLayout $Folder
        if($layout.protectedPack -or $layout.loader -in 'Mixed','Vanilla'){Refuse 'Resolve the server loader or protected pack before changing JARs.'}
        $tx=Invoke-EccModTransaction -EccRoot $Policy.EccRoot -GameRoot $Folder -Kind Minecraft -Prefix $Policy.Prefix -Revision $Policy.Revision -CanApply $Policy.CanApply -ManagePackage $package -ManageAction $InputData.action
        return @{transactionId=$tx.Id;message='Managed mod changed. Check Downloads for recovery and restart the server to load changes.';restartRequired=$true}
    }
    $selected=@($entries|Where-Object {$_.Id -ceq $InputData.transactionId -and $_.CanRestore})
    if($selected.Count -ne 1){Refuse 'Refresh Downloads. Restore newer changes and dependent mods first.'}
    if($Game -eq 'SPT'){Assert-EccSptStopped $roots}
    $receipt=$selected[0]
    Invoke-EccModTransaction -EccRoot $Policy.EccRoot -GameRoot $scopes[$receipt.Kind] -Kind $receipt.Kind -Prefix $Policy.Prefix -Revision $Policy.Revision -CanApply $Policy.CanApply -RestoreId $receipt.Id -ReceiptHash $receipt.ReceiptHash
    @{message='Restored the selected transaction. Restart to load the restored files.';restartRequired=$true}
}

function Invoke-EccModProvider($InputData,$Policy,[string]$Game,[string]$Folder,$SavedProfile){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        if($InputData.op -in 'History','Restore','Manage'){$reply=Invoke-ModHistoryAction $InputData $Policy $Game $Folder $SavedProfile}
        else{
            $packs=$InputData.packs -is [bool] -and $InputData.packs
            $ctx=@{Policy=$Policy;Game=$Game;Kind=$Game;Folder=$Folder;Packs=$packs;Cache=@{}
                Version=([string]$InputData.gameVersion).Trim();Loader=[string]$InputData.loader
                Selection=@($InputData.optional);Roots=[ordered]@{};Stack=@{};Chosen=@{};Installed=@{};Names=@{}
                Expected=@{};Remove=@{};Optional=@{};Conflicts=@{};Changes=[Collections.Generic.List[object]]::new()}
            if($packs){$ctx.Kind+='Pack';$ctx.Version='';$ctx.Loader='';$ctx.Selection=@()}
            if($Game -eq 'Minecraft'){
                $ctx.GameId=432
                $ctx.Classes=@(if($packs){4471}else{6})
            }elseif($Game -eq 'Hytale'){
                $ctx.GameId=$Policy.Api.GameId
                $ctx.Classes=@($Policy.Api.ClassId)
                $ctx.Loader='Hytale'
                if($packs){
                    $classes=(Read-ModApi $ctx "categories?gameId=$($ctx.GameId)&classesOnly=true").data
                    $ctx.Classes=@($classes|Where-Object {$_.gameId -eq $ctx.GameId -and $_.slug -in 'modpacks','server-packs','packs'}|ForEach-Object {$_.id})+$ctx.Classes
                }
            }else{Refuse 'Select Minecraft or Hytale for CurseForge.'}
            switch($InputData.op){
                Search {$reply=Find-ModProjects $ctx $InputData}
                Versions {
                    $project=Get-ModProject $ctx $InputData.projectId
                    $localPack=if($packs -and $Game -eq 'Minecraft'){Get-MinecraftLayout $Folder}
                    $releases=@(Get-ModReleases $ctx $project)
                    $versions=@(foreach($release in $releases){
                        $side=Get-ModSide $release.gameVersions
                        $refs=@{required=$null;optional=$null;conflicts=$null}
                        if($null -ne $release.dependencies){
                            foreach($kind in 'required','optional','conflicts'){
                                $relation=@{required=3;optional=2;conflicts=5}[$kind]
                                $refs[$kind]=@(foreach($edge in $release.dependencies){
                                    if($edge.relationType -eq $relation){"Project $(Get-ModNumber $edge.modId)"}
                                })
                            }
                        }
                        $row=@{id=(Get-ModNumber $release.id);name=(Get-ModText $release.displayName)
                          required=$refs.required;optional=$refs.optional;conflicts=$refs.conflicts
                          loaders=@(Get-ModLoaders $release.gameVersions);side=$side
                          manual=(Test-ModManualJar $ctx $project $release)
                          versions=@($release.gameVersions|Select-Object -First 36|ForEach-Object {Get-ModText $_ 90})
                          available=(($packs -or $side -ne 'Client') -and $release.isAvailable -eq $true -and !$release.isEarlyAccessContent -and $project.allowModDistribution -ne $false)}
                        if($localPack -and $localPack.protectedPack){
                            $fileLabel=Get-ModText $release.fileName
                            $exclude=@($release.gameVersions)+@($localPack.version,$localPack.loaderVersion)
                            $label=Get-MinecraftPackLabel $fileLabel -ExcludedVersions $exclude
                            if(!$label.version){$label=Get-MinecraftPackLabel $row.name -ExcludedVersions $exclude}
                            $kind=if($release.isServerPack){'Server archive'}else{'Release with paired server archive'}
                            $comparison=if(!$label.version -or !$localPack.packVersion){'Compare publisher labels manually'}
                                elseif($label.version -eq $localPack.packVersion){'Same version label'}
                                else{'Different version label'}
                            $row.description="$kind - $fileLabel - $comparison. Verify the project and release before installing."
                            $row.packVersion=$label.version
                        }
                        $row
                    })
                    $reply=@{versions=$versions;name=(Get-ModText $project.name);message='Read publisher releases.'}
                    if($localPack -and $localPack.protectedPack){
                        $comparisonClock=[Diagnostics.Stopwatch]::StartNew()
                        try{$reply.comparison=Compare-EccPackReleases $localPack $project $releases $versions}
                        finally{if($script:eccWork){Complete-EccSpan 'Compare-EccPackReleases' $comparisonClock (!$reply.comparison)}}
                    }
                }
                {$_ -in 'Plan','Apply'} {
                    try{$plan=New-ModPlan $ctx $InputData}
                    catch [IO.InvalidDataException]{
                        if($InputData.op -ne 'Plan'){throw}
                        $plan=@{ok=$false;issues=@($_.Exception.Message);changes=@();optional=@();token='';destination=''}
                    }
                    if($InputData.op -eq 'Plan'){$reply=@{plan=$plan;message='Reviewed proposed changes. No files were installed.'}}
                    else{
                        if(!$plan.ok -or $InputData.token -isnot [string] -or $plan.token -cne $InputData.token){Refuse 'The release or inventory changed. Review the plan again.'}
                        $reply=Install-ModPlan $ctx $plan
                    }
                }
                default {Refuse 'Unsupported mod operation.'}
            }
        }
        $failed=$false
        return $reply
    }catch [OperationCanceledException]{throw}
    catch [IO.InvalidDataException]{throw}
    catch{Refuse 'Could not confirm the mod operation. Check archive format, permissions and Downloads before retrying.'}
    finally{if($script:eccWork){Complete-EccSpan 'Invoke-EccModProvider' $timer $failed}}
}
