# Public Forge API. Only metadata from a fresh response can select a download.
function Get-SptForgeParent([string]$Base,[switch]$ReadOnly){
    if([IO.File]::Exists("$PSScriptRoot\LocalGuards.ps1")){
        . "$PSScriptRoot\LocalGuards.ps1"
        $configured=Get-EccDownloadFolder -Root $Base -Kind Mods -ReadOnly:$ReadOnly
        if($configured){return "$configured\SPT"}
    }elseif([IO.File]::Exists("$Base\Config\Settings.json")){
        Refuse 'Missing download folder support. Repair the desktop installation.'
    }
    "$Base\Requirements\GameWork\SPT"
}

function Get-SptForgeCaches([string]$Base,[string]$Prefix,[switch]$ReadOnly,[switch]$Inventory){
    if($Prefix -cnotmatch '\A[A-Z0-9_-]{1,32}\z'){Refuse 'Invalid SPT profile prefix.'}
    try{
        $parent=Get-SptForgeParent $Base -ReadOnly:($ReadOnly -or $Inventory)
        Assert-EccStoragePath "$parent\$Prefix"
    }catch{
        if(!$Inventory){throw}
        # An offline download drive must not disable installed-mod controls.
        $parent="$Base\Requirements\GameWork\SPT"
    }
    foreach($dir in @($parent,"$Base\Requirements\GameWork\SPT","$Base\Requirements\Downloads\SPT") | Select-Object -Unique){
        $path="$dir\$Prefix"
        Assert-EccStoragePath $path
        $path
    }
}

function Get-SptForgeReceipt([string]$Archive){
    $base=[IO.Path]::GetDirectoryName($PSScriptRoot)
    $cache=[IO.Path]::GetDirectoryName($Archive)
    $parent=[IO.Path]::GetDirectoryName($cache)
    $prefix=[IO.Path]::GetFileName($cache)
    $leaf=[IO.Path]::GetFileName($Archive)
    if($prefix -cnotmatch '\A[A-Z0-9_-]{1,32}\z' -or $leaf -notmatch '\A[1-9][0-9]{0,12}-[1-9][0-9]{0,12}\.zip\z'){
        Refuse 'Invalid Forge receipt selection.'
    }
    if($parent -in "$base\Requirements\GameWork\SPT","$base\Requirements\Downloads\SPT"){
        $receipt="$Archive.json"
    }else{
        # Keep verification metadata inside ECC. A different download folder
        # must never inherit a receipt for a same-named archive.
        $sha=[Security.Cryptography.SHA256]::Create()
        try{$key=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($parent.ToUpperInvariant()))).Replace('-','')}
        finally{$sha.Dispose()}
        $receipt="$base\Requirements\GameWork\SPTReceipts\$key\$prefix\$leaf.json"
    }
    Assert-EccStoragePath $receipt
    if([IO.File]::Exists($receipt) -and (Get-Item -LiteralPath $receipt -Force -ErrorAction Stop).LinkType){Refuse 'Linked Forge receipt.'}
    $receipt
}

function Assert-SptForgeCache([string]$Path,[switch]$Directory,[switch]$Transfer){
    $base=[IO.Path]::GetDirectoryName($PSScriptRoot)
    $parent="$(Get-SptForgeParent $base)\"
    $pattern=if($Directory){'\A[A-Z0-9_-]{1,32}\z'}
        elseif($Transfer){'\A[A-Z0-9_-]{1,32}\\[a-f0-9]{32}\.zip\z'}
        else{'\A[A-Z0-9_-]{1,32}\\[1-9][0-9]{0,9}-[1-9][0-9]{0,9}\.zip\z'}
    if(!$Path.StartsWith($parent,[StringComparison]::OrdinalIgnoreCase) -or $Path.Substring($parent.Length) -cnotmatch $pattern){
        throw 'Invalid Forge cache path.'
    }
    Assert-EccPortableStorage $base
    Assert-EccStoragePath $Path
    if([IO.File]::Exists($Path) -and (Get-Item -LiteralPath $Path -Force -ErrorAction Stop).LinkType){throw 'Linked Forge cache file.'}
}

function Remove-SptForgeTransfer([string]$Path){
    # Called only after CreateNew. A settings change must not redirect cleanup
    # to the new folder or leave a partial ZIP in the original one.
    $base=[IO.Path]::GetDirectoryName($PSScriptRoot)
    Assert-EccPortableStorage $base
    Assert-EccStoragePath $Path
    $file=[IO.FileInfo]::new($Path)
    $parent=$file.Directory.Parent
    if($file.Name -cnotmatch '\A[a-f0-9]{32}\.zip\z' -or $file.Directory.Name -cnotmatch '\A[A-Z0-9_-]{1,32}\z'){
        Refuse 'Invalid Forge transfer name.'
    }
    if(![string]::Equals($parent.FullName,"$base\Requirements\GameWork\SPT",[StringComparison]::OrdinalIgnoreCase)){
        if($parent.Name -cne 'SPT' -or $parent.Parent.Name -cne 'Mods'){Refuse 'Invalid Forge transfer folder.'}
        . "$PSScriptRoot\LocalGuards.ps1"
        $null=Assert-EccDownloadFolder -Root $base -Path $parent.Parent.Parent.FullName
    }
    if($file.Exists -and (Get-Item -LiteralPath $Path -Force -ErrorAction Stop).LinkType){Refuse 'Linked Forge transfer.'}
    [IO.File]::Delete($Path)
}

function Read-SptForgeUrl([uri]$uri,[string]$path,[long]$expected=0) {
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$false
    Add-Type -AssemblyName System.Net.Http
    $handler=[Net.Http.HttpClientHandler]::new()
    $handler.AllowAutoRedirect=$false
    $handler.UseCookies=$false
    $client=[Net.Http.HttpClient]::new($handler)
    $client.DefaultRequestHeaders.UserAgent.ParseAdd('EtheriumCommandCenter/1.0')
    $client.MaxResponseContentBufferSize=8MB
    $mode=if($path){[Net.Http.HttpCompletionOption]::ResponseHeadersRead}else{[Net.Http.HttpCompletionOption]::ResponseContentRead}
    $timer=[Threading.CancellationTokenSource]::new()
    $timer.CancelAfter($(if($path){120000}else{20000}))
    $created=$false
    try {
        for($hop=0;$hop -le 6;$hop++){
            $hosts=@('sp-mod.com')
            if($path -and $hop){$hosts+=@('github.com','release-assets.githubusercontent.com','objects.githubusercontent.com','codeload.github.com','raw.githubusercontent.com')}
            if(!$uri.IsAbsoluteUri -or $uri.Scheme -ne 'https' -or $uri.Port -ne 443 -or $uri.UserInfo -or $uri.IdnHost -notin $hosts){
                throw 'Unsupported Forge download destination. Use the mod page for manual installation.'
            }
            $response=$client.GetAsync($uri,$mode,$timer.Token).GetAwaiter().GetResult()
            try {
                $code=[int]$response.StatusCode
                if($path -and $code -in 301,302,303,307,308 -and $response.Headers.Location){
                    $uri=[uri]::new($uri,$response.Headers.Location)
                    continue
                }
                if($code -ne 200){throw "Forge request failed (HTTP $code)."}
                $length=$response.Content.Headers.ContentLength
                if(!$path){

                    return ($response.Content.ReadAsStringAsync().GetAwaiter().GetResult() | ConvertFrom-Json -ErrorAction Stop)
                }
                if($expected -lt 4 -or $expected -gt 512MB -or ($null -ne $length -and $length -ne $expected)){throw 'Unexpected Forge archive size.'}
                $inputStream=$response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
                Assert-SptForgeCache $path -Transfer
                $file=[IO.File]::Open($path,'CreateNew','Write','None')
                $created=$true
                try {
                    $buffer=[byte[]]::new(65536)
                    while(($n=$inputStream.ReadAsync($buffer,0,$buffer.Length,$timer.Token).GetAwaiter().GetResult()) -gt 0){
                        if($file.Position+$n -gt $expected){throw 'Oversized Forge download.'}
                        $file.Write($buffer,0,$n)
                    }
                    if($file.Position -ne $expected){throw 'Incomplete Forge download.'}
                } finally {$file.Dispose()}
                return
            } finally {$response.Dispose()}
        }
        throw 'Too many Forge redirects.'
    } catch {
        $failed=$_
        if($created){Remove-SptForgeTransfer $path}
        throw
    } finally {
        $timer.Dispose();$client.Dispose()
        if($script:eccWork){
            $span=if($path){'SptForgeTransfer'}else{'SptForgeMetadata'}
            Complete-EccSpan $span $clock $failed
        }
    }
}

function Get-SptForgeMod($modId){
    if([string]$modId -cnotmatch '\A[1-9][0-9]{0,9}\z'){throw 'Select a valid Forge mod.'}
    $result=Read-SptForgeUrl "https://sp-mod.com/api/v0/mod/${modId}?include=versions"
    if(!$result.success -or [string]$result.data.id -ne [string]$modId){throw 'Forge mod unavailable.'}
    return $result.data
}

function ConvertFrom-SptForgeText([string]$value,[int]$limit=4096){
    if(!$value){return ''}
    # Forge descriptions are HTML. Send bounded plain text only, even for
    # malformed markup. The desktop renders this value through textContent.
    $plain=$value.Substring(0,[Math]::Min(65536,$value.Length)) -replace '<[^<>]{0,2048}>',' '
    $plain=([Net.WebUtility]::HtmlDecode($plain) -replace '[\s\x00-\x1f]+',' ').Trim()
    if($plain.Length -gt $limit){return $plain.Substring(0,$limit-3)+'...'}
    $plain
}
function Get-SptForgeListing($mod){
    $summary=ConvertFrom-SptForgeText $mod.teaser 600
    $description=ConvertFrom-SptForgeText $mod.description
    if(!$description){$description=$summary}
    if(!$summary){$summary=ConvertFrom-SptForgeText $description 600}
    $thumbnail=if([string]$mod.thumbnail -cmatch '\Ahttps://files\.sp-mod\.com/mods/[A-Za-z0-9_-]{1,128}\.(?:png|jpe?g|webp)\z'){$mod.thumbnail}else{''}
    $link=''
    if([string]$mod.id -cmatch '\A[1-9][0-9]{0,9}\z' -and [string]$mod.slug -cmatch '\A[A-Za-z0-9_-]{1,160}\z'){
        $link="https://sp-mod.com/mod/$($mod.id)/$($mod.slug)"
    }
    @{id=$mod.id;name=(ConvertFrom-SptForgeText $mod.name 256);summary=$summary;description=$description
      url=$link
      author=(ConvertFrom-SptForgeText $mod.owner.name 128);category=(ConvertFrom-SptForgeText $mod.category.title 128)
      downloads=$mod.downloads;thumbnail=$thumbnail}
}
function Get-SptForgeBytes($release){
    $value=[string]$release.content_length
    if($value -cmatch '\A[1-9][0-9]{0,14}\z'){return [long]$value}
}
function Get-SptForgeRestriction($modId,$release){
    if([string]$release.id -notmatch '\A[1-9][0-9]{0,9}\z' -or
       $release.link -isnot [string] -or
       $release.link -cnotmatch "\Ahttps://sp-mod\.com/mod/download/$modId/(?!\.{1,2}(?:/|$))[A-Za-z0-9_+.-]+(?:/(?!\.{1,2}(?:/|$))[A-Za-z0-9_+.-]+)*/?\z"){
        return 'Use the Forge project page for this release.'
    }
    if($release.builds.verification_status -contains 'failed'){return 'Forge verification failed. Choose a different release.'}
    $size=Get-SptForgeBytes $release
    if(!$size -or $size -lt 4 -or $size -gt 512MB){return 'Missing or unsupported archive size. Check the Forge project page.'}
    return ''
}
function Get-SptForgeRequirements($modId){
    # Project details omit dependencies. Match release metadata by ID only.
    # A missing dependency response is distinct from an empty list.
    $requirements=@{}
    try{
        $details=Read-SptForgeUrl "https://sp-mod.com/api/v0/mod/$modId/versions?include=dependencies&sort=-published_at&per_page=20"
        if($details.success){
            foreach($entry in $details.data){
                if($entry.dependencies -isnot [array]){continue}
                $deps=@(foreach($dep in $entry.dependencies){
                    if([string]$dep.id -match '\A[1-9][0-9]{0,9}\z'){@{id=$dep.id;name=(ConvertFrom-SptForgeText $dep.name 256)}}
                })
                if($deps.Count -eq $entry.dependencies.Count){$requirements[[string]$entry.id]=$deps}
            }
        }
    }catch{Write-Verbose 'Forge dependency metadata unavailable. Review requirements on the project page.'}
    return $requirements
}
function Invoke-SptForge($request){
    switch($request.op){
        Search {
            $page=1
            if($null -ne $request.page){$page=[int]$request.page}
            $query=([string]$request.query).Trim()
            if($page -lt 1 -or $page -gt 10000 -or $query.Length -gt 120){throw 'Invalid Forge search.'}
            $url="https://sp-mod.com/api/v0/mods?per_page=20&page=$page"
            if($query){$url+='&query='+[uri]::EscapeDataString($query)}else{$url+='&sort=-downloads'}
            $result=Read-SptForgeUrl $url
            if(!$result.success){throw 'Forge search unavailable.'}
            $items=@(foreach($mod in $result.data){
                if([string]$mod.id -notmatch '\A[1-9][0-9]{0,9}\z'){continue}
                Get-SptForgeListing $mod
            })
            return @{items=$items;more=[bool]$result.links.next}
        }
        Versions {
            $mod=Get-SptForgeMod $request.modId
            $listing=Get-SptForgeListing $mod
            $requirements=Get-SptForgeRequirements $mod.id
            $releaseCounts=@{}
            foreach($v in $mod.versions){$releaseCounts[[string]$v.id]++}
            $versions=@(foreach($v in $mod.versions){
                if([string]$v.id -notmatch '\A[1-9][0-9]{0,9}\z'){continue}
                $reason=Get-SptForgeRestriction $mod.id $v
                if($releaseCounts[[string]$v.id] -gt 1){$reason='Duplicate release ID. Review the Forge project page before downloading.'}
                @{id=$v.id;version=(ConvertFrom-SptForgeText $v.version 80);spt=(ConvertFrom-SptForgeText $v.spt_version_constraint 120)
                  url=$listing.url;hash=[string]$v.sha256;fika=(ConvertFrom-SptForgeText $v.fika_compatibility 32)
                  description=(ConvertFrom-SptForgeText $v.description);downloads=$v.downloads;bytes=(Get-SptForgeBytes $v)
                  required=$requirements[[string]$v.id];restricted=[bool]$reason;reason=$reason}
            })
            $listing.versions=$versions
            return $listing
        }
        default {throw 'Unknown Forge operation.'}
    }
}

function Save-SptForgeArchive($request,[string]$path){
    if([string]$request.versionId -notmatch '\A[1-9][0-9]{0,9}\z'){throw 'Select a valid Forge version.'}
    $mod=Get-SptForgeMod $request.modId
    $matchesFound=@($mod.versions | Where-Object {[string]$_.id -eq [string]$request.versionId})
    if($matchesFound.Count -ne 1){throw 'Forge version unavailable.'}
    $v=$matchesFound[0]
    $reason=Get-SptForgeRestriction $mod.id $v
    if($reason){throw $reason}
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    Read-SptForgeUrl $v.link $path ([long]$v.content_length)
    try {
        $stream=[IO.File]::OpenRead($path)
        $sha=[Security.Cryptography.SHA256]::Create()
        try{
            $signature=[byte[]]::new(4)
            if($stream.Read($signature,0,4) -ne 4 -or [BitConverter]::ToString($signature) -ne '50-4B-03-04'){
                throw [IO.InvalidDataException]::new('Unsupported Forge archive. ECC requires a ZIP. Follow the author instructions for 7z or RAR files.')
            }
            $stream.Position=0
            $hash=[BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','')
        }
        finally{$sha.Dispose();$stream.Dispose()}
        if($v.sha256 -and $hash -ne $v.sha256){throw 'Forge SHA-256 mismatch.'}
        $zip=[IO.Compression.ZipFile]::OpenRead($path)
        try {if(!$zip.Entries.Count){throw 'Empty Forge ZIP.'}} finally {$zip.Dispose()}
        $requirements=Get-SptForgeRequirements $mod.id
        Assert-SptForgeCache $path -Transfer
        $required=$null
        if($requirements.ContainsKey([string]$v.id)){$required=@($requirements[[string]$v.id]|ForEach-Object {$_.id})}
        return @{modId=$mod.id;versionId=$v.id;hash=$hash;version=$v.version;name=(ConvertFrom-SptForgeText $mod.name 256)
          spt=$v.spt_version_constraint;size=$v.content_length;fika=$v.fika_compatibility;required=$required}
    } catch {Remove-SptForgeTransfer $path;throw}
}

function Publish-SptForgeDownload($request,[string]$cacheRoot){
    $zip="$cacheRoot\$($request.modId)-$($request.versionId).zip"
    $temp="$cacheRoot\$([guid]::NewGuid().ToString('N')).zip"
    Assert-SptForgeCache $cacheRoot -Directory
    Assert-SptForgeCache $zip
    $receipt=Get-SptForgeReceipt $zip
    if([IO.File]::Exists($zip)){Refuse 'Already downloaded. Open Downloads to install.'}
    if([IO.File]::Exists($receipt)){Refuse 'A Forge receipt already exists. Check the ECC Downloads cache before retrying.'}
    [void][IO.Directory]::CreateDirectory($cacheRoot)
    $ownTemp=$ownReceipt=$false
    try{
        try{$metadata=Save-SptForgeArchive $request $temp}
        catch{Refuse 'Download failed. Check the Forge release and connection. ECC accepts ZIP files up to 512 MiB from supported Forge and GitHub hosts. Use manual installation for 7z or RAR. No mod was installed.'}
        $ownTemp=$true
        if($metadata.hash -notmatch '^[A-Fa-f0-9]{64}$'){Refuse 'The downloaded file could not be verified.'}
        $bytes=[Text.Encoding]::UTF8.GetBytes(($metadata|ConvertTo-Json -Compress))
        Assert-SptForgeCache $zip
        $receipt=Get-SptForgeReceipt $zip
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($receipt))
        Assert-EccStoragePath $receipt
        $stream=[IO.File]::Open($receipt,'CreateNew','Write','None')
        $ownReceipt=$true
        try{$stream.Write($bytes,0,$bytes.Length)}finally{$stream.Dispose()}
        Assert-SptForgeCache $temp -Transfer
        Assert-SptForgeCache $zip
        [IO.File]::Move($temp,$zip)
        $ownTemp=$ownReceipt=$false
    }finally{
        # Never remove a pre-existing file after a failed CreateNew, or
        # touch a destination that a profile claimed during the transfer.
        if($ownReceipt){Assert-EccStoragePath $receipt;[IO.File]::Delete($receipt)}
        if($ownTemp){Remove-SptForgeTransfer $temp}
    }
}
