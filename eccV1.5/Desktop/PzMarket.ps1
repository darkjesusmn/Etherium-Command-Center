# Dot-sourced by GameToolsBridge. Steam supplies data only, never paths or commands.
function Read-PzSteam {
    param([ValidateSet('Browse','Details','Dependencies','Metadata')][string]$Kind,[string]$WorkshopId,[string]$Query,[string]$Category,[int]$Page,[string[]]$WorkshopIds)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $client=$null
    try{
        if($Kind -eq 'Metadata'){
            if(!$WorkshopIds.Count -or $WorkshopIds.Count -gt 32 -or ($WorkshopIds -cnotmatch '\A[1-9][0-9]{0,19}\z').Count){Refuse 'Invalid Workshop metadata batch.'}
        }elseif($Kind -ne 'Browse' -and $WorkshopId -cnotmatch '\A[1-9][0-9]{0,19}\z'){Refuse 'Select a valid Steam Workshop item.'}
        Add-Type -AssemblyName System.Net.Http
        $handler=[Net.Http.HttpClientHandler]::new()
        $handler.AllowAutoRedirect=$false
        $handler.UseCookies=$false
        $handler.AutomaticDecompression=[Net.DecompressionMethods]'GZip,Deflate'
        $client=[Net.Http.HttpClient]::new($handler)
        $client.Timeout=[TimeSpan]::FromSeconds(15)
        $client.MaxResponseContentBufferSize=4194304
        $client.DefaultRequestHeaders.UserAgent.ParseAdd('ECC/1.5')
        try{
            if($Kind -in 'Details','Metadata'){
                if($Kind -eq 'Details'){$WorkshopIds=@($WorkshopId)}
                $form='itemcount='+$WorkshopIds.Count
                for($i=0;$i -lt $WorkshopIds.Count;$i++){$form+="&publishedfileids%5B$i%5D="+$WorkshopIds[$i]}
                $body=[Net.Http.StringContent]::new($form,[Text.Encoding]::UTF8,'application/x-www-form-urlencoded')
                $response=$client.PostAsync('https://api.steampowered.com/ISteamRemoteStorage/GetPublishedFileDetails/v1/',$body).GetAwaiter().GetResult()
            }else{
                if($Kind -eq 'Browse'){
                    $sort=if($Query){'textsearch'}else{'trend'}
                    $url='https://steamcommunity.com/workshop/browse/?appid=108600&searchtext='+[uri]::EscapeDataString($Query)+"&browsesort=$sort&section=readytouseitems&p=$Page&l=english"
                    if($Category){$url+='&requiredtags%5B%5D='+[uri]::EscapeDataString($Category)}
                }else{$url="https://steamcommunity.com/sharedfiles/filedetails/?id=$WorkshopId&l=english"}
                $response=$client.GetAsync($url).GetAwaiter().GetResult()
            }
            if(!$response.IsSuccessStatusCode){throw 'HTTP failure'}
            $text=$response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        }catch{
            if($response -and [int]$response.StatusCode -eq 429){Refuse 'Steam is limiting requests. Wait a few minutes before searching again.'}
            Refuse 'Steam Workshop did not respond. Check internet access and try again shortly.'
        }
        $failed=$false
        return $text
    }catch{
        $failed=$_
        throw
    }finally{
        if($client){$client.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Read-PzSteam' $clock $failed}
    }
}

function Get-PzArtwork($entry){
    # Keep cookies, links, query parameters and non-Steam hosts out of the WebView.
    $url=([string]$entry.preview_url).Split('?')[0]
    if($url -cmatch '\Ahttps://(?:images\.steamusercontent\.com|steamuserimages-a\.akamaihd\.net|shared\.fastly\.steamstatic\.com)/ugc/[0-9]+/[0-9a-fA-F]{16,80}/?\z'){return $url}
    return ''
}
function Get-PzMetadata([string[]]$WorkshopIds){
    $json=Read-PzSteam -Kind Metadata -WorkshopIds $WorkshopIds
    try{$entries=(ConvertFrom-Json -InputObject $json).response.publishedfiledetails}
    catch{Refuse 'Steam returned unreadable Workshop metadata.'}
    $seen=@{}
    foreach($entry in $entries){
        $id=[string]$entry.publishedfileid
        if($entry.result -ne 1 -or $entry.consumer_app_id -ne 108600 -or $entry.banned -or $entry.visibility -ne 0 -or
           $id -cnotin $WorkshopIds -or $seen[$id]){continue}
        $seen[$id]=$true
        $summary=[Net.WebUtility]::HtmlDecode([string]$entry.description)
        $title=[string]$entry.title
        @{workshopId=$id;name=$title.Substring(0,[Math]::Min(180,$title.Length));artwork=(Get-PzArtwork $entry)
          description=$summary.Substring(0,[Math]::Min(360,$summary.Length));bytes=[string]$entry.file_size
          subscriptions=[string]$entry.subscriptions;updated=[string]$entry.time_updated
          tags=@($entry.tags|Where-Object {$_.tag -and $_.tag.Length -le 64}|Select-Object -First 32 -ExpandProperty tag)}
    }
}
function Search-PzMarket {
    param($Request)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        $query=([string]$Request.query).Trim()
        $category=([string]$Request.category).Trim()
        $page=1
        if($null -ne $Request.page -and (![int]::TryParse([string]$Request.page,[ref]$page) -or $page -lt 1 -or $page -gt 10000)){Refuse 'Select a valid Workshop page.'}
        if($query.Length -gt 120 -or $query -match '[\x00-\x1f]'){Refuse 'Use a Workshop search of up to 120 characters.'}
        if($category -in 'All','All categories'){$category=''}
        if($category -eq 'Maps'){$category='Map'}
        if($category -eq 'QOL'){$category='QoL'}
        if($category -cnotin '','Build 40','Build 41','Build 42','Weapons','Vehicles','Map','Items','Clothing/Armor','QoL','Multiplayer','Military','Models','Textures','Balance','Hardmode','Realistic','Misc','Animals','Audio','Building','Characters','Crafting','Farming','Food','Framework','Interface','Literature','Loot','Skills','Traits','Silly/Fun','Language/Translation','WIP'){Refuse 'Select a supported Workshop category.'}
        $html=Read-PzSteam -Kind Browse -Query $query -Category $category -Page $page
        # The public browse page embeds a JSON query result within a JSON string.
        # Decode only the matching query, never evaluate Steam's page scripts.
        try{
            $start=$html.IndexOf('{\"eresult\":1,\"current_page\":',[StringComparison]::Ordinal)
            $end=$html.IndexOf(',\"dataUpdateCount\":',$start,[StringComparison]::Ordinal)
            if($start -lt 0 -or $end -le $start){throw 'Malformed page'}
            $encoded=$html.Substring($start,$end-$start)
            $json=(ConvertFrom-Json -InputObject ('{"data":"'+$encoded+'"}')).data
            $data=ConvertFrom-Json -InputObject $json
            if($data.current_page -ne $page -or $null -eq $data.results){throw 'Unexpected search results'}
        }catch{Refuse 'Steam did not return a readable Workshop page. Try a Workshop item ID instead.'}
        $items=[Collections.Generic.List[object]]::new()
        foreach($entry in $data.results){
            if($entry.consumer_appid -ne 108600 -or $entry.file_type -ne 0 -or $entry.banned -or [string]$entry.publishedfileid -cnotmatch '\A[1-9][0-9]{0,19}\z'){continue}
            $items.Add(@{workshopId=[string]$entry.publishedfileid;name=[string]$entry.title;description=[string]$entry.short_description;tags=@($entry.tags | ForEach-Object {$_.tag})
                artwork=(Get-PzArtwork $entry);updated=[string]$entry.time_updated;subscriptions=[string]$entry.subscriptions;bytes=[string]$entry.file_size})
        }
        $failed=$false
        return @{items=$items.ToArray();more=($data.total_pages -gt $page);page=$page;total=[int]$data.total_count}
    }catch{$failed=$_;throw}
    finally{if($script:eccWork){Complete-EccSpan 'Search-PzMarket' $clock $failed}}
}

function Get-PzMarketItem {
    param([string]$WorkshopId)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        $json=Read-PzSteam -Kind Details -WorkshopId $WorkshopId
        try{$entries=(ConvertFrom-Json -InputObject $json).response.publishedfiledetails}
        catch{Refuse 'Steam did not return readable Workshop item details.'}
        if(@($entries).Count -ne 1){Refuse 'Steam could not find this Workshop item.'}
        $entry=$entries[0]
        if($entry.result -ne 1 -or $entry.consumer_app_id -ne 108600 -or [string]$entry.publishedfileid -cne $WorkshopId -or $entry.banned -or $entry.visibility -ne 0){
            Refuse 'Choose a public Project Zomboid Workshop item.'
        }
        $tags=@($entry.tags|ForEach-Object {$_.tag})
        $versions=@(foreach($tag in $tags){if($tag -match '^Build (4[0-9])$'){$Matches[1]}})
        $mods=[Collections.Generic.List[object]]::new()
        $warnings=[Collections.Generic.List[string]]::new()
        $description=[Net.WebUtility]::HtmlDecode([string]$entry.description)
        $ids=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $owner=$WorkshopId
        foreach($line in $description -split '[\r\n]+'){
            $plain=($line -replace '(?i)\[/?(?:b|i|u|code|h[123])\]','').Trim()
            if($plain -match '^Workshop\s*ID\s*:\s*(\d+)\s*$'){$owner=$Matches[1];continue}
            if($owner -cne $WorkshopId -or $plain -notmatch '^Mod\s*ID\s*:\s*(.+)$'){continue}
            $id=$Matches[1].Trim().TrimStart('\')
            if($id -cnotmatch '\A[\p{L}\p{N}_.!+() -]{1,128}\z'){continue}
            if($ids.Add($id)){$mods.Add(@{id=$id;name=[string]$entry.title;requires=@();versions=$versions})}
        }
        if(!$mods.Count){$warnings.Add('No unambiguous Mod ID was published. Check the Workshop page or import the downloaded mod instead.')}
        if($description -match '(?im)^\s*Map Folder\s*:'){$warnings.Add('This item lists map folders. Review Map and load order in Config Editor before starting.')}
        $deps=[Collections.Generic.List[string]]::new()
        try{
            $html=Read-PzSteam -Kind Dependencies -WorkshopId $WorkshopId
            $start=$html.IndexOf('id="RequiredItems"',[StringComparison]::Ordinal)
            if($start -ge 0){
                # Each dependency is a link containing its own div. End at the container close.
                $group=[regex]::Match($html.Substring($start),'(?is)^.*?</a>\s*</div>')
                if(!$group.Success){throw 'Missing dependency list'}
                foreach($hit in [regex]::Matches($group.Value,'https://steamcommunity\.com/(?:workshop|sharedfiles)/filedetails/\?id=([1-9][0-9]{0,19})"')){
                    $wid=$hit.Groups[1].Value
                    if(!$deps.Contains($wid)){$deps.Add($wid)}
                }
                if(!$deps.Count){throw 'No readable dependencies'}
            }elseif(!$html.Contains('workshopItemTitle')){throw 'No item page'}
        }catch{$warnings.Add('Could not check required Workshop items. Review dependencies on Steam before adding.')}
        $failed=$false
        return @{workshopId=$WorkshopId;name=[string]$entry.title;description=$description;tags=$tags;mods=$mods.ToArray();dependencies=$deps.ToArray();warnings=$warnings.ToArray()
            artwork=(Get-PzArtwork $entry);updated=[string]$entry.time_updated;subscriptions=[string]$entry.subscriptions;bytes=[string]$entry.file_size}
    }catch{$failed=$_;throw}
    finally{if($script:eccWork){Complete-EccSpan 'Get-PzMarketItem' $clock $failed}}
}
