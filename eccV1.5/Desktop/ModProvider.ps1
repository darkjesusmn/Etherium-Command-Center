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
function Stop-ModProviderRequest([string]$Code,[string]$Message){
    # Tie the reason to this failure. Optional metadata lookups can recover
    # and must never leave a stale reason on an unrelated refusal.
    $errorRecord=[IO.InvalidDataException]::new($Message)
    $errorRecord.Data['Ecc.ModReason']=$Code
    throw $errorRecord
}
function Read-ModApi($Context,[string]$Route,$Payload=$null){
    Assert-ModJob $Context.Policy
    if(!$Payload -and $Context.Cache.ContainsKey($Route)){return $Context.Cache[$Route]}
    if($Context.Cache.Count -ge 300){Refuse 'Too many provider requests. Review a smaller batch.'}
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        if($Context.Policy.ApiFixture -is [scriptblock]){
            $value=& $Context.Policy.ApiFixture $Route $Payload
        }else{
            $key=$Context.Policy.Api.ApiKey
            if(!$key){Refuse 'Configure CurseForge access before browsing.'}
            $options=@{TimeoutSec=25}
            if($Payload){
                $options=@{Method='Post';Body=($Payload|ConvertTo-Json -Compress);ContentType='application/json';TimeoutSec=10}
            }
            $response=Invoke-WebRequest -Uri ("https://api.curseforge.com/v1/"+$Route) -Headers @{'x-api-key'=$key;Accept='application/json'} -UseBasicParsing -MaximumRedirection 0 @options -ErrorAction Stop
            if($response.StatusCode -ne 200 -or $response.RawContentLength -gt 8MB){Stop-ModProviderRequest tool.modUnavailable 'Unexpected catalog response. Try a narrower search.'}
            $value=$response.Content | ConvertFrom-Json -ErrorAction Stop
        }
        if($null -eq $value.data){Stop-ModProviderRequest tool.modUnavailable 'CurseForge did not return the requested data. Check distribution permissions.'}
        if(!$Payload){$Context.Cache[$Route]=$value}
        $failed=$false
        return $value
    }catch [IO.InvalidDataException]{$failed=$_;throw}
    catch [OperationCanceledException]{$failed=$_;throw}
    catch{
        $failed=$_
        $cause=$_.Exception.GetBaseException()
        if($cause -is [TimeoutException] -or ($cause -is [Net.WebException] -and $cause.Status -eq [Net.WebExceptionStatus]::Timeout)){
            Stop-ModProviderRequest tool.modTimeout 'CurseForge did not respond in time. Check connectivity before retrying.'
        }
        if($cause -is [UnauthorizedAccessException]){
            Stop-ModProviderRequest tool.modDenied 'Windows denied access to the catalog request. Check account permissions before retrying.'
        }
        switch([int]$_.Exception.Response.StatusCode){
            401 {Stop-ModProviderRequest tool.modAuth 'CurseForge rejected the API key.'}
            403 {Stop-ModProviderRequest tool.modDenied 'CurseForge denied access to this resource.'}
            429 {Stop-ModProviderRequest tool.modRate 'CurseForge rate limit reached. Retry later.'}
            default {Stop-ModProviderRequest tool.modUnavailable 'CurseForge unavailable. Check network access and the project ID.'}
        }
    }finally{if($script:eccWork){Complete-EccSpan 'Read-ModApi' $timer $failed}}
}
function Initialize-ModFileIdentity {
    if('Ecc.ModFileIdentity' -as [type]){return}
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Security.Cryptography;
namespace Ecc {
 public sealed class ModFileIdentity {
    public readonly uint Fingerprint;
    public readonly string Sha1;
    public ModFileIdentity(string path) {
        // CurseForge uses MurmurHash2 (seed 1) over bytes excluding TAB, LF, CR and space.
        // Count first so large files never need to be buffered in memory.
        using(var stream=File.OpenRead(path))
        using(var sha=SHA1.Create()) {
            byte[] buf=new byte[65536];
            uint count=0;
            int n;
            while((n=stream.Read(buf,0,buf.Length))>0) {
                sha.TransformBlock(buf,0,n,buf,0);
                for(int i=0;i<n;i++) if(Keep(buf[i])) count++;
            }
            sha.TransformFinalBlock(buf,0,0);
            Sha1=BitConverter.ToString(sha.Hash).Replace("-","");
            stream.Position=0;
            unchecked {
                const uint m=0x5bd1e995;
                uint h=count^1u, k=0;
                int shift=0;
                while((n=stream.Read(buf,0,buf.Length))>0) {
                    for(int i=0;i<n;i++) {
                        if(!Keep(buf[i])) continue;
                        k|=(uint)buf[i]<<shift;
                        shift+=8;
                        if(shift==32) {
                            k*=m; k^=k>>24; k*=m;
                            h=h*m^k;
                            k=0; shift=0;
                        }
                    }
                }
                if(shift!=0) h=(h^k)*m;
                h^=h>>13; h*=m; Fingerprint=h^(h>>15);
            }
        }
    }
    static bool Keep(byte b) { return b!=9 && b!=10 && b!=13 && b!=32; }
 }
}
'@
}

function Get-ModThumbnail($Project){
    $url=[string]$Project.logo.thumbnailUrl
    if(!$url){$url=[string]$Project.logo.url}
    if($url.Length -gt 600 -or $url -cnotmatch '\Ahttps://(?:media|mediafilez)\.forgecdn\.net/avatars/[a-zA-Z0-9_./%-]+\.(?:png|jpe?g|webp)\z' -or
       $url -match '\.\.|%2[eEfF]|%5[cC]'){return ''}
    return $url
}

function Get-ModRelations($File){
    $refs=@{required=$null;optional=$null;conflicts=$null}
    if($null -ne $File.dependencies){
        foreach($kind in 'required','optional','conflicts'){
            $relation=@{required=3;optional=2;conflicts=5}[$kind]
            $refs[$kind]=@(foreach($edge in $File.dependencies){
                if($edge.relationType -eq $relation){"Project $(Get-ModNumber $edge.modId)"}
            })
        }
    }
    return $refs
}

function Resolve-ModMatchBatch($Context,$Batch){
    $ids=@($Batch|ForEach-Object {$_.identity.Fingerprint}|Sort-Object -Unique)
    $data=(Read-ModApi $Context "fingerprints/$($Context.GameId)" @{fingerprints=$ids}).data
    $matched=@(foreach($entry in $Batch){
        $row=$entry.row
        $exact=@(foreach($hit in $data.exactMatches){
            $file=$hit.file
            if($file.gameId -ne $Context.GameId -or $file.isServerPack -or $file.fileFingerprint -ne $entry.identity.Fingerprint){continue}
            $sha=@($file.hashes|Where-Object {$_.algo -eq 1})
            if($sha.Count -eq 1 -and $sha[0].value -eq $entry.identity.Sha1){$hit}
        })
        if($exact.Count -ne 1){
            if(!$exact.Count -and $entry.identity.Fingerprint -in $data.unmatchedFingerprints){$row.status='Unmatched'}
            continue
        }
        $file=$exact[0].file
        $row.projectId=Get-ModNumber $file.modId
        $row.fileId=Get-ModNumber $file.id
        $row.current=$row.release=Get-ModText $file.displayName
        if(!$row.current){$row.current=$row.release=Get-ModText $file.fileName}
        @{row=$row;hit=$exact[0]}
    })
    if(!$matched.Count){return}
    $projects=@{}
    $body=@{modIds=@($matched|ForEach-Object {[int]$_.row.projectId}|Sort-Object -Unique)}
    foreach($project in (Read-ModApi $Context 'mods' $body).data){
        if($project.gameId -eq $Context.GameId -and $project.classId -in $Context.Classes){$projects["$($project.id)"]=$project}
    }
    foreach($entry in $matched){
        $row=$entry.row
        $project=$projects[$row.projectId]
        if(!$project){continue}
        $row.displayName=Get-ModText $project.name
        $row.author=Get-ModText ($project.authors|Select-Object -First 1).name
        $row.description=Get-ModText $project.summary 750
        $installed=$entry.hit.file
        $row.category=Get-ModText ($project.categories|Select-Object -First 1).name
        $row.thumbnail=Get-ModThumbnail $project
        $row.side=Get-ModSide $installed.gameVersions
        $row.loaders=@(Get-ModLoaders $installed.gameVersions)
        $row.gameVersions=@($installed.gameVersions | Where-Object {$_ -notin 'Client','Server','Forge','Fabric','NeoForge','Quilt'} | Select-Object -First 36 | ForEach-Object {Get-ModText $_ 90})
        $refs=Get-ModRelations $installed
        foreach($kind in $refs.Keys){$row[$kind]=$refs[$kind]}
        $loader=$Context.Loader
        $version=$Context.Version
        if($Context.Game -eq 'Minecraft'){
            if($loader -notin 'NeoForge','Forge','Fabric','Quilt' -or !$version){continue}
        }
        $latest=@($project.latestFiles)+@($entry.hit.latestFiles) | Where-Object {
            $_.gameId -eq $Context.GameId -and "$($_.modId)" -eq $row.projectId -and $_.fileName -match '\.jar\z' -and
            $_.isAvailable -eq $true -and !$_.isEarlyAccessContent -and !$_.isServerPack -and $_.releaseType -eq 1 -and
            (Get-ModSide $_.gameVersions) -ne 'Client' -and (!$version -or $version -in $_.gameVersions) -and
            ($Context.Game -eq 'Hytale' -or $loader -in $_.gameVersions) -and $_.fileDate
        } | Sort-Object {[datetimeoffset]$_.fileDate},{[int]$_.id} -Descending | Select-Object -First 1
        if(!$latest){continue}
        $row.latestId=Get-ModNumber $latest.id
        $row.latest=Get-ModText $latest.displayName
        if(!$row.latest){$row.latest=Get-ModText $latest.fileName}
        if($row.latestId -eq $row.fileId){$row.status='Current'}
        elseif($installed.fileDate -and [datetimeoffset]$latest.fileDate -gt [datetimeoffset]$installed.fileDate){
            $row.update=$true
            $row.status='Update available'
        }
    }
}

function Get-ModOwnership($Context,$Receipts){
    $paths=@{}
    $seen=@{}
    foreach($receipt in $Receipts){
        if($receipt.Status -ne 'Installed'){continue}
        if($receipt.Kind -eq $Context.Game){
            foreach($item in $receipt.Packages){
                if($seen[$item.ProjectId]){continue}
                $seen[$item.ProjectId]=$true
                if($item.State -ne 'Removed' -and $item.Path){$paths[$item.Path]='managed'}
            }
        }elseif($Context.Game -eq 'Hytale' -and $receipt.Kind -eq 'HytalePack' -and $receipt.PackId -like 'active-*' -and !$seen.activePack){
            $seen.activePack=$true
            $store=Get-EccModStore $Context.Policy.EccRoot $Context.Policy.Prefix $Context.Policy.Revision
            $scope=Get-EccModScope $Context.Policy.EccRoot $Context.Folder
            $mods=Get-EccHytalePackMods $store $receipt $receipt.PackId $scope
            foreach($rel in $mods.Keys){$paths[[IO.Path]::GetFileName($rel)]='pack'}
        }
    }
    return $paths
}

function Get-InstalledModMatches($Context){
    if(!$Context.Policy.ApiFixture -and !$Context.Policy.Api.ApiKey){return @{items=@();needsKey=$true;message='Configure CurseForge access to identify installed mods.'}}
    Initialize-ModFileIdentity
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $folders=@('mods')
    if($Context.Game -eq 'Hytale'){$folders+='mods_disabled'}
    else{
        $layout=Get-MinecraftLayout $Context.Folder $Context.Policy
        if($layout.version){$Context.Version=$layout.version}
        if($layout.loader -ne 'Unknown'){$Context.Loader=$layout.loader}
    }
    $items=[Collections.Generic.List[object]]::new()
    $batch=[Collections.Generic.List[object]]::new()
    $message='Checked installed JARs against CurseForge stable releases.'
    try{
        $owners=@{}
        if($Context.Game -eq 'Hytale'){
            $history=Get-EccModHistory -EccRoot $Context.Policy.EccRoot -GameRoot $Context.Folder -Prefix $Context.Policy.Prefix -Revision $Context.Policy.Revision
            $owners=Get-ModOwnership $Context $history
        }
        foreach($folder in $folders){
            $dir=LocalPath "$($Context.Folder)\$folder"
            if(![IO.Directory]::Exists($dir)){continue}
            foreach($file in Get-ChildItem -LiteralPath $dir -File -ErrorAction Stop){
                if($file.Name -notmatch '\.jar(?:\.disabled)?\z' -or $file.LinkType -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint)){continue}
                Assert-ModJob $Context.Policy
                if($items.Count -ge 2000 -or $clock.Elapsed.TotalSeconds -ge 75){Refuse 'Partial CurseForge results. Inventory or time limit reached.'}
                $row=@{name=$file.Name;disabled=($folder -eq 'mods_disabled' -or $file.Extension -eq '.disabled');status='Unchecked';update=$false}
                if($owners[$file.Name]){$row.origin=$owners[$file.Name];$row.managed=$row.origin -eq 'managed'}
                $items.Add($row)
                if(!$file.Length -or $file.Length -gt 1GB){continue}
                try{$identity=[Ecc.ModFileIdentity]::new($file.FullName)}catch{continue}
                $batch.Add(@{row=$row;identity=$identity})
                if($batch.Count -eq 32){Resolve-ModMatchBatch $Context $batch;$batch.Clear()}
            }
        }
        if($batch.Count){Resolve-ModMatchBatch $Context $batch}
    }catch [IO.InvalidDataException]{$message=$_.Exception.Message}
    @{items=$items.ToArray();message=$message}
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
        $thumbnail=Get-ModThumbnail $row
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
                if($file.isServerPack -is [bool] -and $file.isServerPack){
                    if($file.fileName -notmatch '\.zip\z' -or (Get-ModSide $file.gameVersions) -eq 'Client'){continue}
                }elseif(!$file.serverPackFileId){continue}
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
    # Resolve pairs from this listing only. Review fetches the exact ZIP if
    # pagination omitted it, but a client alone cannot establish availability.
    $servers=@{}
    $targets=[string[]]::new($Releases.Count)
    $exact=[Collections.Generic.List[int]]::new()
    $paired=[Collections.Generic.List[int]]::new()
    for($i=0;$i -lt $Releases.Count;$i++){
        $file=$Releases[$i]
        $id="$($file.id)"
        if($id -eq $Layout.packFileId){$exact.Add($i)}
        if($file.isServerPack -is [bool] -and $file.isServerPack){
            $targets[$i]=$id
            $servers[$id]=if($servers.ContainsKey($id)){$null}else{$i}
        }else{
            $targets[$i]="$($file.serverPackFileId)"
            $archiveNumber=0
            if($targets[$i] -notmatch '\A[1-9][0-9]{0,9}\z' -or ![int]::TryParse($targets[$i],[ref]$archiveNumber)){
                Refuse 'CurseForge returned an invalid server archive ID. Refresh the release list or check the project on CurseForge before updating. No files were changed.'
            }
            if($targets[$i] -eq $Layout.packFileId){$paired.Add($i)}
        }
    }
    for($i=0;$i -lt $Releases.Count;$i++){
        $id=$targets[$i]
        if(!$servers.ContainsKey($id)){$Rows[$i].comparison='Check server archive'}
        elseif($null -eq $servers[$id] -or !$Rows[$servers[$id]].available){$Rows[$i].available=$false}
    }
    # ECC records the server ZIP. A publisher listing may only include its
    # paired client release. Prefer an exact ID and reject ambiguous fallbacks.
    if(!$Layout.packProjectId -or !$Layout.packFileId){return 'No saved CurseForge release ID. Compare project and version labels manually.'}
    if($Layout.packConflict){return 'The pack manifest and saved CurseForge instance disagree. Confirm the installed release manually.'}
    if("$($Project.id)" -ne $Layout.packProjectId){return 'Different CurseForge project. This list cannot establish an update.'}
    if(!$exact.Count){$exact=$paired}
    if($exact.Count -ne 1){return 'Recorded release missing or ambiguous in the returned files. Check the publisher listing.'}
    $known=$Releases[$exact[0]]
    $baseline=[DateTimeOffset]::MinValue
    $dated=[DateTimeOffset]::TryParse([string]$known.fileDate,[ref]$baseline)
    $archive=$targets[$exact[0]]
    $newer=$false
    for($i=0;$i -lt $Releases.Count;$i++){
        $release=$Releases[$i]
        $row=$Rows[$i]
        $target=$targets[$i]
        if($target -eq $archive){$row.comparison='Recorded release';continue}
        if(!$row.available -or $null -eq $servers[$target]){continue}
        $server=$Releases[$servers[$target]]
        $stamp=[DateTimeOffset]::MinValue
        if(!$dated -or ![DateTimeOffset]::TryParse([string]$server.fileDate,[ref]$stamp)){continue}
        if($stamp -gt $baseline -and $release.releaseType -eq 1 -and $server.releaseType -eq 1){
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
        if(!$Context.Packs -or ($file.isServerPack -is [bool] -and $file.isServerPack)){break}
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
        if($file.isServerPack -isnot [bool] -or !$file.isServerPack -or $name -notmatch '\.zip\z' -or
           (Get-ModSide $file.gameVersions) -eq 'Client'){Refuse 'Select an explicitly identified server ZIP.'}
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
function Get-ExactLocalJar($Context,$Id,$FileId,$Owners){
    $project=Get-ModProject $Context $Id
    $file=Get-ModRelease $Context $project $FileId
    $sha1=($file.hashes|Where-Object algo -eq 1|Select-Object -First 1).value
    $mods=LocalPath "$($Context.Folder)\mods"
    if(![IO.Directory]::Exists($mods)){Refuse 'No local mods folder. Refresh installed mods.'}
    Initialize-ModFileIdentity
    $candidate=$null
    $count=0
    $roots=@($mods)
    if($Context.Game -eq 'Hytale'){$roots+=LocalPath "$($Context.Folder)\mods_disabled"}
    foreach($dir in $roots){
        if(![IO.Directory]::Exists($dir)){continue}
        foreach($path in [IO.Directory]::EnumerateFiles($dir)){
            if($path -notmatch '\.jar(?:\.disabled)?\z'){continue}
            Assert-ModJob $Context.Policy
            if(++$count -gt 2000){Refuse 'Too many local JARs to verify a unique match.'}
            $name=[IO.Path]::GetFileName((LocalPath $path))
            if([IO.FileInfo]::new($path).Length -ne $file.fileLength){continue}
            $stream=[IO.File]::OpenRead($path)
            try{
                [Ecc.ModStageIO]::EnsureRegular($stream)
                $local=[Ecc.ModFileIdentity]::new($path)
                if($local.Sha1 -ne $sha1){continue}
                if($candidate -or $dir -ne $mods -or $name -match '\.disabled\z' -or $Owners[$name] -or
                   $name -match '[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]' -or [IO.File]::Exists((LocalPath "$path.disabled")) -or
                   ($Context.Game -eq 'Hytale' -and [IO.File]::Exists((LocalPath "$($Context.Folder)\mods_disabled\$name")))){
                    Refuse 'The matching JAR is disabled, already managed or ambiguous. Review the installed copies.'
                }
                $candidate=@{ProjectId=$Id;FileId=$FileId;Path=(Assert-EccModFile $Context.Kind $name)
                    Sha256=(Get-EccModHash $path);Fingerprint=$local.Fingerprint
                    Required=@($file.dependencies|Where-Object relationType -eq 3|ForEach-Object {Get-ModNumber $_.modId})}
                Assert-EccModDestination $Context.LocalClaims $mods $name
            }finally{$stream.Dispose()}
        }
    }
    if(!$candidate){Refuse 'The installed JAR no longer matches this release. Refresh installed mods.'}
    $hits=(Read-ModApi $Context "fingerprints/$($Context.GameId)" @{fingerprints=@($candidate.Fingerprint)}).data
    $matchesFound=@(foreach($hit in $hits.exactMatches){
        $f=$hit.file
        if($f.gameId -ne $Context.GameId -or $f.isServerPack -or $f.fileFingerprint -ne $candidate.Fingerprint){continue}
        $hashes=@($f.hashes|Where-Object algo -eq 1)
        if($hashes.Count -eq 1 -and $hashes[0].value -eq $sha1){$f}
    })
    if($matchesFound.Count -ne 1 -or "$($matchesFound[0].modId)" -cne $Id -or "$($matchesFound[0].id)" -cne $FileId){
        Refuse 'A unique CurseForge project and file match could not be verified. Refresh installed mods.'
    }
    return $candidate
}

function Resolve-ModDependency($Context,[string]$Id){
    Assert-ModJob $Context.Policy
    $adoptLocal=$false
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
    if($Context.UpdatePack){
        $layout=$Context.Layout
        $loaders=@(Get-ModLoaders $file.gameVersions)
        if(!$layout.version -or $layout.loader -notin 'Forge','NeoForge','Fabric','Quilt'){
            Refuse 'Verify the installed Minecraft game version and loader before updating this pack.'
        }
        if($layout.version -notin $file.gameVersions -or $layout.loader -notin $loaders){
            Refuse 'The server archive does not match this Minecraft version or loader.'
        }
    }elseif($Context.Packs){
        $target=Get-EccModTarget $Context.Policy.EccRoot $Context.Folder $Context.Kind $Context.PackId
        if($Context.HytalePackReview){
            if(![IO.Directory]::Exists($target)){Refuse 'The managed Hytale pack folder is missing. Check Downloads before updating.'}
            if($existing.FileId -eq "$($file.id)"){return}
            $Context.PackFolder=$target
            if($Context.HytaleActive){Assert-HytalePackRoot $target}
            if($Context.AdoptingPack){
                $Context.ActiveHashes=Get-HytaleAdoptionHashes $Context
            }else{
                $store=Get-EccModStore $Context.Policy.EccRoot $Context.Policy.Prefix $Context.Policy.Revision
                $scope=Get-EccModScope $Context.Policy.EccRoot $Context.Folder
                $Context.ActiveHashes=Get-EccHytalePackMods $store $Context.HytalePackReceipt $Context.PackId $scope
                foreach($path in $Context.ActiveHashes.Keys){
                    Assert-ModJob $Context.Policy
                    Assert-EccModDestination $Context.LocalClaims $target $path
                    $oldPath=LocalPath "$target\$path"
                    if(![IO.File]::Exists($oldPath) -or (Get-EccModHash $oldPath) -ne $Context.ActiveHashes[$path]){
                        Refuse 'A managed Hytale pack mod is missing, disabled or changed. Review the installation before updating.'
                    }
                }
            }
        }elseif([IO.Directory]::Exists($target) -or [IO.File]::Exists($target)){Refuse 'This server pack already has a folder. ECC will not merge or replace it.'}
    }else{
        $adoptLocal=$Context.AdoptProject -eq $Id -and $existing.FileId -eq "$($file.id)"
        $name=if($adoptLocal){$existing.Path}else{$file.fileName}
        Assert-EccModDestination $Context.LocalClaims "$($Context.Folder)\mods" $name
        $target=LocalPath "$($Context.Folder)\mods\$name"
        if($Context.Game -eq 'Hytale' -and [IO.File]::Exists((LocalPath "$($Context.Folder)\mods_disabled\$name"))){
            Refuse 'A disabled Hytale mod already uses this filename. Review the disabled copy first.'
        }
        if($existing){
            $old=Assert-EccModFile $Context.Kind $existing.Path
            $oldFile=LocalPath "$($Context.Folder)\mods\$old"
            if(![IO.File]::Exists($oldFile) -or (Get-EccModHash $oldFile) -ne $existing.Sha256){Refuse 'Managed JAR is missing, disabled or changed. Review it before updating.'}
            if($existing.FileId -eq "$($file.id)" -and !$adoptLocal){return}
            if($old -eq $name){$Context.Expected[$old]=$existing.Sha256}
            else{$Context.Remove[$old]=$existing.Sha256}
        }
        if($Context.Names.ContainsKey($name) -or [IO.Directory]::Exists($target) -or
           ([IO.File]::Exists($target) -and !$Context.Expected.ContainsKey($name)) -or [IO.File]::Exists("$target.disabled")){
            Refuse 'An existing file or another project uses this name. No automatic overwrite.'
        }
        $Context.Names[$name]=$true
    }
    $action=if($existing -or $Context.UpdatePack -or $Context.AdoptingPack){'update'}else{'install'}
    $manual=$Id -eq $Context.ManualProject
    $change=[ordered]@{projectId=$Id;fileId="$($file.id)";name=(Get-ModText $project.name)
        version=(Get-ModText $file.displayName);action=$action;path=$file.fileName;bytes=[long]$file.fileLength
        manual=$manual;priorFileId=[string]$existing.FileId
        addedRequired=@($required | Where-Object {$_ -notin $existing.Required})
        removedRequired=@($existing.Required | Where-Object {$_ -and $_ -notin $required})
        sha1=($file.hashes|Where-Object algo -eq 1|Select-Object -First 1).value;required=$required.ToArray()}
    if($adoptLocal){
        $change.path=$existing.Path
        $change.adoptLocal=$true
        $change.localHash=$existing.Sha256
        Assert-ModJar $oldFile $Context
    }elseif($manual){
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
function Get-ActivePackHashes($Context){
    $paths=[Collections.Generic.Stack[string]]::new()
    foreach($dir in 'mods','kubejs','scripts','resourcepacks','global_packs','patchouli_books'){
        if([IO.Directory]::Exists((LocalPath "$($Context.Folder)\$dir"))){$paths.Push($dir)}
    }
    $hashes=[ordered]@{}
    $marker=LocalPath "$($Context.Folder)\ECC-Pack.json"
    if([IO.File]::Exists($marker)){$hashes['ECC-Pack.json']=Get-EccModHash $marker}
    $count=0
    while($paths.Count){
        $dir=$paths.Pop()
        foreach($entry in [IO.Directory]::EnumerateFileSystemEntries((LocalPath "$($Context.Folder)\$dir"))){
            Assert-ModJob $Context.Policy
            if(++$count -gt 30000){Refuse 'Too many pack files to review safely.'}
            $rel="$dir\$([IO.Path]::GetFileName($entry))"
            if($dir -eq 'mods' -and $rel -notmatch '\.jar\z'){continue}
            $path=LocalPath $entry
            if($Context.LocalClaims[$path]){continue}
            if([IO.Directory]::Exists($path)){
                if($dir -ne 'mods'){$paths.Push($rel)}
            }elseif(!(Test-EccModConfig $rel)){
                $hashes[$rel]=Get-EccModHash $path
            }
        }
    }
    return $hashes
}
function Assert-HytalePackRoot($Folder){
    $jar=LocalPath "$Folder\HytaleServer.jar"
    if(![IO.File]::Exists($jar) -or ![IO.FileInfo]::new($jar).Length -or
       ![IO.Directory]::Exists((LocalPath "$Folder\mods")) -or [IO.File]::Exists((LocalPath "$Folder\server.jar"))){
        Refuse 'Select the stopped Hytale server folder containing HytaleServer.jar and mods.'
    }
    $file=[IO.File]::OpenRead($jar)
    try{[Ecc.ModStageIO]::EnsureRegular($file)}finally{$file.Dispose()}
}

function Get-HytaleAdoptionHashes($Context){
    $target=$Context.PackFolder
    $mods=LocalPath "$target\mods"
    if(![IO.Directory]::Exists($mods)){Refuse 'Choose an existing Hytale pack with JAR or ZIP files in mods.'}
    $hashes=@{}
    $length=0
    foreach($path in [IO.Directory]::EnumerateFiles($mods)){
        if($path -notmatch '\.(jar|zip)\z'){continue}
        Assert-ModJob $Context.Policy
        $name=[IO.Path]::GetFileName($path)
        $rel=Assert-EccModFile HytalePack "mods\$name" -ActivePack
        if($Context.Owners[$name] -or $Context.LocalClaims[$path]){continue}
        if([IO.File]::Exists((LocalPath "$target\mods_disabled\$name")) -or [IO.File]::Exists((LocalPath "$path.disabled"))){
            Refuse 'An enabled and a disabled mod share a name. Resolve the conflict before adopting the pack.'
        }
        $length+=$name.Length
        if($hashes.Count -ge 1024 -or $length -gt 49152){Refuse 'Too many local files to review in one Hytale pack adoption.'}
        $hashes[$rel]=Get-EccModHash $path
    }
    if(!$hashes.Count){Refuse 'No unmanaged Hytale pack JAR or ZIP files found in mods.'}
    return $hashes
}

function Select-HytalePackFiles($Context,$Stage){
    # Keep the existing launcher, server settings, universe and manual files.
    $files=[Collections.Generic.List[object]]::new()
    if(!$Context.AdoptingPack){
        foreach($path in $Context.ActiveHashes.Keys){$Context.Remove[$path]=$Context.ActiveHashes[$path]}
    }
    $added=[Collections.Generic.List[string]]::new()
    $length=0
    foreach($file in $Stage.Files){
        $rel=$file.RelativePath
        if($rel -notmatch '^mods\\[^\\]+\.(jar|zip)\z'){continue}
        $null=Assert-EccModFile HytalePack $rel -ActivePack
        Assert-EccModDestination $Context.LocalClaims $Context.PackFolder $rel
        $length+=$rel.Length
        if($files.Count -ge 1024 -or $length -gt 49152){Refuse 'Too many Hytale mods for one pack review.'}
        $target=LocalPath "$($Context.PackFolder)\$rel"
        $disabled=LocalPath "$($Context.PackFolder)\mods_disabled\$([IO.Path]::GetFileName($rel))"
        if([IO.File]::Exists($disabled) -or [IO.File]::Exists((LocalPath "$target.disabled")) -or [IO.Directory]::Exists($target)){
            Refuse 'A disabled mod or folder conflicts with this Hytale pack update.'
        }
        if($Context.ActiveHashes.ContainsKey($rel)){
            $Context.Expected[$rel]=$Context.ActiveHashes[$rel]
            $Context.Remove.Remove($rel)
        }elseif([IO.File]::Exists($target)){Refuse 'An unmanaged Hytale mod already uses this name. No automatic overwrite.'}
        else{$added.Add([IO.Path]::GetFileName($rel))}
        $files.Add($file)
    }
    if(!$files.Count){Refuse 'Choose a Hytale server pack with JAR or ZIP files directly in mods. Follow publisher instructions for other layouts.'}
    $Context.AddedJars=$added.ToArray()
    if($Context.AdoptingPack){
        $Context.ManualJars=@(foreach($rel in $Context.ActiveHashes.Keys){
            if(!$Context.Expected.ContainsKey($rel)){[IO.Path]::GetFileName($rel)}
        })
        foreach($name in $Context.RemoveManual){
            if($name -isnot [string] -or $name -cnotin $Context.ManualJars -or $Context.Remove.ContainsKey("mods\$name")){
                Refuse 'Choose each removal once from the reviewed manual mod list.'
            }
            $Context.Remove["mods\$name"]=$Context.ActiveHashes["mods\$name"]
        }
    }
    $Stage.Files=$files.ToArray()
}

function Select-ActivePackFiles($Context,$Stage,$Change){
    $files=[Collections.Generic.List[object]]::new()
    $mods=LocalPath "$($Context.Folder)\mods"
    if([IO.Directory]::Exists($mods)){
        foreach($path in [IO.Directory]::EnumerateFiles($mods,'*.jar')){
            if($Context.LocalClaims[$path]){continue}
            if($path -match '\.jar\z' -and !$Context.ActiveHashes.Contains("mods\$([IO.Path]::GetFileName($path))")){
                Refuse 'A new mod appeared during download. Review the pack again.'
            }
        }
    }
    foreach($rel in $Context.ActiveHashes.Keys){
        if($rel -match '^mods\\'){$Context.Remove[$rel]=$Context.ActiveHashes[$rel]}
    }
    $jars=0
    foreach($file in $Stage.Files){
        $rel=$file.RelativePath
        if($rel -notmatch '^mods\\[^\\]+\.jar\z'){continue}
        $null=Assert-EccModFile MinecraftPack $rel -ActivePack
        Assert-EccModDestination $Context.LocalClaims $Context.Folder $rel
        $jars++
        $Context.Remove.Remove($rel)
        if([IO.File]::Exists((LocalPath "$($Context.Folder)\$rel.disabled"))){Refuse 'A disabled JAR conflicts with the server pack.'}
        if($Context.ActiveHashes.Contains($rel)){$Context.Expected[$rel]=$Context.ActiveHashes[$rel]}
        $files.Add($file)
    }
    if(!$jars){Refuse 'Choose a ready-to-use server archive with JARs directly in mods. Installer-only archives cannot update this profile.'}
    $exclude=@($Context.Chosen[$Change.projectId].gameVersions)+@($Context.Layout.loaderVersion)
    $version=(Get-MinecraftPackLabel $Change.path -ExcludedVersions $exclude).version
    if(!$version){$version=(Get-MinecraftPackLabel $Change.version -ExcludedVersions $exclude).version}
    if(!$version){$version=$Change.version}
    # The authenticated ECC transaction already tracks installation and undo.
    $Stage|Add-Member -NotePropertyName PackVersion -NotePropertyValue ([string]$version)
    $Stage.Files=$files.ToArray()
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
    if($null -ne $InputData.hytalePackTarget -and ($Context.Kind -ne 'HytalePack' -or $InputData.hytalePackTarget -isnot [string] -or
       $InputData.hytalePackTarget -cnotin 'active','folder')){Refuse 'Choose a supported Hytale server pack destination.'}
    $Context.HytaleActive=$InputData.hytalePackTarget -ceq 'active'
    $Context.PackId=if($Context.HytaleActive -or $Context.UpdatePack){"active-$id"}else{$id}
    $Context.LocalClaims=Get-EccLocalModClaims $Context.Policy.EccRoot $Context.Folder $Context.Kind $Context.PackId
    $oldJarCount=0
    $destination=if($Context.UpdatePack){
        $layout=Get-MinecraftLayout $Context.Folder $Context.Policy
        if(!$layout.protectedPack -or $layout.packConflict -or ($layout.packProjectId -and $layout.packProjectId -ne $id)){
            Refuse 'Choose the matching CurseForge project for this existing Minecraft pack.'
        }
        $Context.Layout=$layout
        $Context.ActiveHashes=Get-ActivePackHashes $Context
        $oldJarCount=@($Context.ActiveHashes.Keys -match '^mods\\').Count
        'Active Minecraft server folder'
    }elseif($Context.HytaleActive){'Active Hytale server folder'}
    elseif($Context.Packs){
        $target=Get-EccModTarget $Context.Policy.EccRoot $Context.Folder $Context.Kind $Context.PackId
        if($target -eq "$($Context.Folder)\ECC-ServerPacks\$id"){"ECC-ServerPacks\$id"}
        else{$target.Substring($Context.Policy.EccRoot.TrimEnd('\').Length+1)}
    }else{'mods'}
    $receipts=@(Get-EccModHistory -EccRoot $Context.Policy.EccRoot -GameRoot $Context.Folder -Prefix $Context.Policy.Prefix -Revision $Context.Policy.Revision)
    $seen=@{}
    foreach($receipt in $receipts){
        if($receipt.Status -eq 'Interrupted'){Refuse 'Finish recovery in Downloads before installing mods.'}
        if($receipt.Status -ne 'Installed' -or $receipt.Kind -ne $Context.Kind){continue}
        if($Context.Packs -and (($Context.UpdatePack -or $Context.HytaleActive) -ne ($receipt.PackId -like 'active-*'))){continue}
        if($Context.HytaleActive -and $receipt.PackId -cne $Context.PackId){Refuse 'Select the previously confirmed project for this active Hytale pack.'}
        foreach($item in $receipt.Packages){
            $key=[string]$item.ProjectId
            if(!$key -or $seen.ContainsKey($key)){continue}
            $seen[$key]=$true
            if($item.State -ne 'Removed'){$Context.Installed[$key]=$item}
            if($Context.Kind -eq 'HytalePack' -and $key -eq $id -and $receipt.PackId -ceq $Context.PackId){$Context.HytalePackReceipt=$receipt}
        }
    }
    $Context.AdoptingPack=($InputData.hytalePackTarget -and !$Context.HytalePackReceipt)
    $Context.HytalePackReview=($Context.AdoptingPack -or $Context.HytalePackReceipt)
    if($Context.AdoptingPack){
        $Context.Owners=if($Context.HytaleActive){Get-ModOwnership $Context $receipts}else{@{}}
        if($null -ne $InputData.removeManual -and ($InputData.removeManual -isnot [array] -or $InputData.removeManual.Count -gt 1024)){
            Refuse 'Select Hytale mod removals from the review list.'
        }
        $Context.RemoveManual=$InputData.removeManual
    }elseif($InputData.removeManual.Count){Refuse 'Manual removals are available only during initial Hytale pack adoption.'}
    if($null -ne $InputData.adoptFileId){
        if($Context.Packs -or $roots.Count -ne 1 -or !$roots[$id] -or $Context.ManualProject -or $Context.Installed[$id]){
            Refuse 'Choose one unmanaged exact JAR match and an explicit target release.'
        }
        $Context.AdoptProject=$id
        $Context.Installed[$id]=Get-ExactLocalJar $Context $id (Get-ModNumber $InputData.adoptFileId) (Get-ModOwnership $Context $receipts)
        $Context.AdoptedJar=$Context.Installed[$id].Path
    }
    foreach($key in $roots.Keys){Resolve-ModDependency $Context $key}
    if($Context.HytalePackReview){$oldJarCount=$Context.ActiveHashes.Count}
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
    if($Context.Packs){$identity.packDestination=$destination}
    if($Context.AdoptProject){
        $identity.adopt=@($Context.AdoptProject,$Context.AdoptedJar,$Context.Installed[$Context.AdoptProject].Sha256)
    }
    if($Context.HytalePackReview){
        $identity.hytale=@($Context.PackId,$Context.PackFolder,$Context.AdoptingPack)
        $identity.files=@($Context.ActiveHashes.Keys | Sort-Object | ForEach-Object {"$_/$($Context.ActiveHashes[$_])"})
    }
    if($Context.UpdatePack){
        $identity.active=@($Context.Folder,$layout.packName,$layout.packProjectId,$layout.packFileId,$layout.packVersion,$layout.version,$layout.loader,$layout.loaderVersion)
        $identity.files=@($Context.ActiveHashes.Keys | Sort-Object | ForEach-Object {"$_/$($Context.ActiveHashes[$_])"})
    }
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
    @{ok=$Context.Changes.Count -gt 0;changes=$Context.Changes.ToArray();optional=@($Context.Optional.Values);oldJarCount=$oldJarCount;adoptedJar=$Context.AdoptedJar
      issues=@(if(!$Context.Changes.Count){'All selected releases are already installed.'});destination=$destination;token=$token}
}

function Resolve-ModDownloadUri([string]$Url){
    $uri=$null
    if(![uri]::TryCreate($Url,[UriKind]::Absolute,[ref]$uri) -or $uri.Scheme -ne 'https' -or !$uri.IsDefaultPort -or
       $uri.UserInfo -or $uri.Host -notmatch '\A(?:edge|mediafilez|media|mediafiles)\.forgecdn\.net\z'){
        Stop-ModProviderRequest tool.modIntegrity 'No approved CurseForge CDN location. Check the publisher download instructions.'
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
        $local=$Change.manual -or $Change.adoptLocal
        if($local){
            $source=if($Change.adoptLocal){"$($Context.Folder)\mods\$($Context.AdoptedJar)"}else{$Context.Policy.ManualJar}
            $source=LocalPath $source
            if($Target -and $source.StartsWith("$($Context.Folder)\",[StringComparison]::OrdinalIgnoreCase)){
                Refuse 'Select the publisher download outside the server folder. Installed mods can be identified without copying them.'
            }
            $stream=[IO.File]::Open($source,'Open','Read','Read')
            [Ecc.ModStageIO]::EnsureRegular($stream)
            if($stream.Length -ne $Change.bytes){Refuse 'The local JAR size differs from the selected release. Choose the exact publisher file.'}
        }else{
            $url=[string]$file.downloadUrl
            if(!$url){$url=[string](Read-ModApi $Context "mods/$($Change.projectId)/files/$($Change.fileId)/download-url").data}
            $uri=Resolve-ModDownloadUri $url
        }
        if(!$local -and $Context.Policy.DownloadFixture -is [scriptblock]){
            $stream=& $Context.Policy.DownloadFixture $file
        }elseif(!$local){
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
                Stop-ModProviderRequest tool.modIntegrity 'Unexpected download length or redirect. No installation attempted.'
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
            if($copied -gt $Change.bytes){
                if(!$local){Stop-ModProviderRequest tool.modIntegrity 'Oversized transfer. No installation attempted.'}
                Refuse 'Oversized transfer. No installation attempted.'
            }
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
            if(!$local){Stop-ModProviderRequest tool.modIntegrity 'Incomplete transfer or checksum mismatch. Existing mods were kept.'}
            Refuse 'Incomplete transfer or checksum mismatch. Existing mods were kept.'
        }
        $digest=[BitConverter]::ToString($sha256.Hash).Replace('-','')
        if($local -and $Target -and $digest -cne $Change.localHash){Refuse 'The local JAR changed after review. Select it again.'}
        $failed=$false
        $digest
    }catch [OperationCanceledException]{$failed=$_;throw}
    catch [IO.InvalidDataException]{$failed=$_;throw}
    catch{
        $failed=$_
        if($Change.manual){Refuse 'ECC could not read the selected JAR. Check file permissions and choose it again.'}
        Stop-ModProviderRequest tool.modTransfer 'CurseForge transfer failed. Check access, storage and connectivity. Existing mods were kept.'
    }
    finally{
        foreach($resource in $output,$stream,$response,$sha256,$sha1){if($resource){$resource.Dispose()}}
        # Only a successful CreateNew gives this operation a partial file to clean.
        if($failed -and $output){[IO.File]::Delete((LocalPath $Target))}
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
            MinecraftPack {'fabric.mod.json';'quilt.mod.json';'META-INF/neoforge.mods.toml';'META-INF/mods.toml';'mcmod.info'}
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
    }catch [IO.InvalidDataException]{$failed=$_;throw}
    catch{$failed=$_;Refuse 'Could not verify the mod archive or descriptor checksum. Select another release.'}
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
        if($Context.HytaleActive){Assert-HytalePackRoot $Context.PackFolder}
        if($Context.AdoptingPack){
            $current=Get-HytaleAdoptionHashes $Context
            if($current.Count -ne $Context.ActiveHashes.Count){Refuse 'Hytale mods changed during download. Review the plan again.'}
            foreach($rel in $current.Keys){
                if($current[$rel] -ne $Context.ActiveHashes[$rel]){Refuse 'Hytale mods changed during download. Review the plan again.'}
            }
        }
        if($Context.UpdatePack){
            $current=Get-MinecraftLayout $Context.Folder $Context.Policy
            foreach($field in 'protectedPack','packConflict','packName','packProjectId','packFileId','packVersion','version','loader','loaderVersion'){
                if($current.$field -cne $Context.Layout.$field){Refuse 'Minecraft server details changed during download. Review the pack again.'}
            }
        }
        if(!$Context.Packs){
            if($Context.AdoptProject){
                $localName=$Context.AdoptedJar
                if([IO.File]::Exists((LocalPath "$($Context.Folder)\mods\$localName.disabled")) -or
                   ($Context.Game -eq 'Hytale' -and [IO.File]::Exists((LocalPath "$($Context.Folder)\mods_disabled\$localName")))){
                    Refuse 'A disabled copy of the adopted JAR appeared. Refresh and review the selection.'
                }
            }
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
function Install-ModPlan($Context,$Plan,[switch]$PreviewPack,[string]$ReviewedToken){
    $policy=$Context.Policy
    if($PreviewPack){
        if(!$Context.UpdatePack -and !$Context.HytalePackReview){Refuse 'Only verified server pack updates support archive preview.'}
    }else{Assert-EccModLease $policy.CanApply}
    $stages=[Collections.Generic.List[object]]::new()
    $downloadRoot=$pending=$null
    if(@($Plan.changes | Where-Object {!$_.manual -and !$_.adoptLocal}).Count){
        if([IO.File]::Exists("$PSScriptRoot\LocalGuards.ps1")){
            . "$PSScriptRoot\LocalGuards.ps1"
            $downloadRoot=Get-EccDownloadFolder -Root $policy.EccRoot -Kind Mods
        }elseif([IO.File]::Exists("$($policy.EccRoot)\Config\Settings.json")){
            Refuse 'Missing download folder support. Repair the desktop installation.'
        }
    }
    $root=LocalPath "$($policy.EccRoot)\Requirements\GameWork\ModStaging"
    $null=[IO.Directory]::CreateDirectory($root)
    $job=Resolve-EccModStageRoot $policy.EccRoot "$root\$([guid]::NewGuid().ToString('N'))"
    [Ecc.ModStageIO]::Reserve($job)
    try{
        foreach($change in $Plan.changes){
            Assert-ModJob $policy
            if($change.adoptLocal){
                $hash=Save-ModTransfer $Context $change ''
                if($hash -cne $change.localHash){Refuse 'The local JAR changed after review. Select it again.'}
                $stages.Add([pscustomobject]@{IdentityOnly=$true;ProjectId=$change.projectId;FileId=$change.fileId
                    Name=$change.name;Required=$change.required;Files=@(@{RelativePath=$change.path;Bytes=$change.bytes;Sha256=$hash})})
                continue
            }
            if($policy.Progress){$null=& $policy.Progress 'Downloading files' $stages.Count $Plan.changes.Count}
            $temp="$job\$($change.fileId).part"
            if($downloadRoot -and !$change.manual){
                $projectNumber=Get-ModNumber $change.projectId
                $releaseNumber=Get-ModNumber $change.fileId
                $extension=if($Context.Packs){'zip'}else{'jar'}
                $cache=LocalPath "$downloadRoot\CurseForge"
                [void][IO.Directory]::CreateDirectory($cache)
                $archive=LocalPath "$cache\$projectNumber-$releaseNumber.$extension"
                $temp="$cache\$([guid]::NewGuid().ToString('N')).part"
            }
            $hash=Save-ModTransfer $Context $change $temp
            if($downloadRoot -and !$change.manual){$pending=$temp}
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
            if($Context.Packs){
                # Filtering a mixed archive can leave a server missing required settings or scripts.
                $pattern=if($Context.Game -eq 'Minecraft'){'\Amods\\[^\\]+\.jar\z'}else{'\Amods\\[^\\]+\.(jar|zip)\z'}
                foreach($item in $staged.Files){
                    if($item.RelativePath -notmatch $pattern -and $item.RelativePath -notmatch '\A(?:readme|license)(?:\.md|\.txt)?\z'){
                        Refuse 'This server pack includes non-mod files. Choose a mods-only archive and follow publisher instructions for server setup.'
                    }
                }
            }
            if($Context.UpdatePack){Select-ActivePackFiles $Context $staged $change}
            elseif($Context.HytalePackReview){Select-HytalePackFiles $Context $staged}
            elseif($Context.Packs){
                $staged.Files=@($staged.Files|Where-Object {$_.RelativePath -match $pattern})
                if(!$staged.Files.Count){Refuse 'Select a server pack with mod archives directly in mods. Install the server separately using publisher instructions.'}
            }
            if($Context.Packs){
                $loader=if($Context.Game -eq 'Hytale'){'Hytale'}elseif($Context.Layout.loader -in 'Fabric','Quilt','Forge','NeoForge'){$Context.Layout.loader}else{'MinecraftPack'}
                foreach($file in $staged.Files){
                    Assert-ModJob $policy
                    $relative=Assert-EccModFile $Context.Kind $file.RelativePath
                    Assert-ModJar "$location\$relative" @{Loader=$loader}
                }
            }
            if($pending){
                Assert-ModJob $policy
                if((Get-EccDownloadFolder -Root $policy.EccRoot -Kind Mods) -ne $downloadRoot){
                    Refuse 'Download folder changed. Review the installation again.'
                }
                if([IO.File]::Exists((LocalPath $archive))){
                    if((Get-EccModHash $archive) -ne $hash){Refuse 'A different download already exists for this release. Check the download folder.'}
                    [Ecc.ModStageIO]::DeleteVerified((LocalPath $pending),$hash)
                }else{
                    if((Get-EccModHash $pending) -ne $hash){Refuse 'The download changed during staging.'}
                    [Ecc.ModStageIO]::MoveOriginal((LocalPath $pending),$archive)
                }
                $pending=$null
            }else{[IO.File]::Delete((LocalPath $temp))}
        }
        if($Context.UpdatePack -or $Context.HytalePackReview){
            # The catalog has no file inventory. Compare the verified ZIP with the
            # local JARs and bind the review to its bytes and exact removal list.
            $names=[Collections.Generic.List[string]]::new()
            $length=0
            foreach($relative in ($Context.Remove.Keys | Sort-Object)){
                $safe=Assert-EccModFile $Context.Kind $relative -ActivePack
                $name=[IO.Path]::GetFileName($safe)
                if($safe -cne "mods\$name" -or $name -match '[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]'){
                    Refuse 'A local mod name cannot be shown safely. Review the mods folder before updating.'
                }
                $length+=$name.Length
                if($names.Count -ge 1024 -or $length -gt 49152){Refuse 'Too many mod removals for one review. Check the server pack manually.'}
                $names.Add($name)
            }
            $bound=Get-ModFingerprint (ConvertTo-Json -Compress -InputObject @($Plan.token,$hash,$names.ToArray()) -Depth 3)
            if($PreviewPack){
                $Plan.token=$bound
                $Plan.removedJars=$names.ToArray()
                if($Context.HytalePackReview){
                    $Plan.hytalePackUpdate=$true
                    $Plan.adoptingPack=$Context.AdoptingPack
                    $Plan.requiresProjectConfirmation=$Context.AdoptingPack
                    $Plan.replacedJars=@($Context.Expected.Keys | Sort-Object | ForEach-Object {[IO.Path]::GetFileName($_)})
                    $Plan.manualJars=@($Context.ManualJars | Sort-Object)
                    $Plan.addedJars=@($Context.AddedJars | Sort-Object)
                    return
                }
                $Plan.packGameVersion=$Context.Layout.version
                $Plan.packLoader=$Context.Layout.loader
                $Plan.requiresProjectConfirmation=!$Context.Layout.packProjectId
                return
            }
            if($ReviewedToken -cne $bound){Refuse 'The server pack or removal list changed. Review the plan again.'}
        }
        $argsTx=@{GameRoot=$Context.Folder;Kind=$Context.Kind;Stage=$stages.ToArray();Expected=$Context.Expected;RemoveExpected=$Context.Remove
            EccRoot=$policy.EccRoot;Prefix=$policy.Prefix;Revision=$policy.Revision;CanApply=$policy.CanApply;Cancelled=$policy.Cancelled}
        if($Context.Packs){$argsTx.PackId=$Context.PackId}
        if($Context.HytalePackReceipt){$argsTx.HytalePackReceipt=$Context.HytalePackReceipt.Id}
        if($Context.AdoptingPack){$argsTx.AdoptHytalePack=$true}
        if($policy.Progress){
            $last=[Diagnostics.Stopwatch]::StartNew()
            $argsTx.Progress={param($n,$total) if($n -eq 1 -or $n -eq $total -or $last.ElapsedMilliseconds -gt 300){
                $null=& $policy.Progress 'Preparing files' $n $total
                $last.Restart()
            }}
        }
        Assert-ModInstallState $Context
        $tx=Invoke-EccModTransaction @argsTx
        $message=if($Context.UpdatePack){"Updated the active pack and removed $($Context.Remove.Count) obsolete JARs. Kept existing configuration, scripts and resources. Check these files and loader requirements before starting."}
        elseif($Context.HytalePackReview){"Updated reviewed mods in $($Plan.destination). Kept worlds, settings, scripts and unselected manual files. Review publisher setup and client requirements before starting."}
        elseif($Context.Packs){"Installed only the pack's mods in $($Plan.destination). Follow publisher instructions for the server, loader and settings before starting."}
        else{"Installed $($Plan.changes.Count) verified releases. Start the server to load them."}
        @{transactionId=$tx.Id;message=$message;restartRequired=$true}
    }finally{
        foreach($path in @($stages|Where-Object StageRoot|ForEach-Object {$_.StageRoot})+@($job)){
            try{Remove-EccModStage $policy.EccRoot $path}
            catch{Complete-EccSpan 'Remove-EccModStage' ([Diagnostics.Stopwatch]::StartNew()) $true}
        }
        if($pending){[Ecc.ModStageIO]::DeleteVerified((LocalPath $pending),$hash)}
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
            if($entry.Kind -in 'MinecraftPack','HytalePack' -and $entry.PackId -like 'active-*'){$key="$($entry.Kind)/active"}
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
        $layout=Get-MinecraftLayout $Folder $Policy
        if($layout.protectedPack -or $layout.loader -in 'Mixed','Vanilla'){Refuse 'Resolve the server loader or protected pack before changing JARs.'}
        $tx=Invoke-EccModTransaction -EccRoot $Policy.EccRoot -GameRoot $Folder -Kind Minecraft -Prefix $Policy.Prefix -Revision $Policy.Revision -CanApply $Policy.CanApply -ManagePackage $package -ManageAction $InputData.action
        return @{transactionId=$tx.Id;message='Managed mod changed. Check Downloads for recovery and restart the server to load changes.';restartRequired=$true}
    }
    if($entries|Where-Object {$_.Id -ceq $InputData.transactionId -and $_.NoRestore}){
        Refuse 'No previous server files were retained for this transaction.'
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
            $ctx.UpdatePack=$InputData.updatePack -is [bool] -and $InputData.updatePack
            if($ctx.UpdatePack -and $ctx.Kind -ne 'MinecraftPack'){Refuse 'Active pack updates require a Minecraft server pack.'}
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
                Identify {$reply=Get-InstalledModMatches $ctx}
                Search {$reply=Find-ModProjects $ctx $InputData}
                Versions {
                    $project=Get-ModProject $ctx $InputData.projectId
                    $localPack=if($packs -and $Game -eq 'Minecraft'){Get-MinecraftLayout $Folder $Policy}
                    $releases=@(Get-ModReleases $ctx $project)
                    $versions=@(foreach($release in $releases){
                        $side=Get-ModSide $release.gameVersions
                        $refs=Get-ModRelations $release
                        $row=@{id=(Get-ModNumber $release.id);name=(Get-ModText $release.displayName)
                          required=$refs.required;optional=$refs.optional;conflicts=$refs.conflicts
                          loaders=@(Get-ModLoaders $release.gameVersions);side=$side
                          manual=(Test-ModManualJar $ctx $project $release)
                          versions=@($release.gameVersions|Select-Object -First 36|ForEach-Object {Get-ModText $_ 90})
                          available=(($packs -or $side -ne 'Client') -and $release.isAvailable -eq $true -and !$release.isEarlyAccessContent -and $project.allowModDistribution -ne $false)}
                        $size=0L
                        if([long]::TryParse([string]$release.fileLength,[ref]$size) -and $size -gt 0){$row.bytes=$size}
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
                        $comparisonError=$null
                        try{$reply.comparison=Compare-EccPackReleases $localPack $project $releases $versions}
                        catch{$comparisonError=$_;throw}
                        finally{if($script:eccWork){Complete-EccSpan 'Compare-EccPackReleases' $comparisonClock $comparisonError}}
                    }
                }
                {$_ -in 'Plan','Apply'} {
                    try{
                        $plan=New-ModPlan $ctx $InputData
                        if(($ctx.UpdatePack -or $ctx.HytalePackReview) -and $plan.ok -and $InputData.op -eq 'Plan'){
                            Install-ModPlan $ctx $plan -PreviewPack
                        }
                    }
                    catch [IO.InvalidDataException]{
                        if($InputData.op -ne 'Plan' -or $_.Exception.Data['Ecc.ModReason']){throw}
                        $plan=@{ok=$false;issues=@($_.Exception.Message);changes=@();optional=@();token='';destination=''}
                    }
                    if($InputData.op -eq 'Plan'){$reply=@{plan=$plan;message='Reviewed proposed changes. No files were installed.'}}
                    else{
                        if(!$plan.ok -or $InputData.token -isnot [string] -or $InputData.token -cnotmatch '\A[A-F0-9]{64}\z' -or
                           (!$ctx.UpdatePack -and !$ctx.HytalePackReview -and $plan.token -cne $InputData.token)){Refuse 'The release or inventory changed. Review the plan again.'}
                        if(($ctx.AdoptingPack -or $ctx.AdoptProject) -and ($InputData.confirmedAdoption -isnot [bool] -or !$InputData.confirmedAdoption)){
                            Refuse 'Confirm adoption of these local files after reviewing all replacements and removals.'
                        }
                        if(($ctx.AdoptingPack -or ($ctx.UpdatePack -and !$ctx.Layout.packProjectId)) -and ($InputData.confirmedProjectId -isnot [string] -or
                           $InputData.confirmedProjectId -cne $plan.changes[0].projectId)){Refuse 'Confirm the matching CurseForge project for this local pack before updating.'}
                        $reply=Install-ModPlan $ctx $plan -ReviewedToken $InputData.token
                    }
                }
                default {Refuse 'Unsupported mod operation.'}
            }
        }
        $failed=$false
        return $reply
    }catch [OperationCanceledException]{$failed=$_;throw}
    catch [IO.InvalidDataException]{$failed=$_;throw}
    catch{$failed=$_;Refuse 'Could not confirm the mod operation. Check archive format, permissions and Downloads before retrying.'}
    finally{if($script:eccWork){Complete-EccSpan 'Invoke-EccModProvider' $timer $failed}}
}
