# Disposable INI, profile and mod folders. PublicSteam runs only public metadata requests.
param([switch]$PublicSteam,[switch]$LinkFixtures)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
. "$PSScriptRoot\PzMarket.ps1"
if($PublicSteam){
    $search=Search-PzMarket @{query='Tsar';page=1}
    $thumbs=@($search.items|Where-Object artwork)
    if(!$search.items.Count -or !$thumbs.Count){throw 'No Workshop results or artwork.'}
    $metadata=@(Get-PzMetadata -WorkshopIds @('2392709985','2282429356'))
    $library=Get-PzMarketItem '2392709985'
    if($library.workshopId -notin $metadata.workshopId -or !$library.mods.Count -or !$library.artwork){throw 'Incomplete library details.'}
    "PASS Steam search $($search.items.Count) rows of $($search.total), $($thumbs.Count) approved artwork URLs, $($metadata.Count) metadata rows. $($library.workshopId) IDs $($library.mods.id -join ',')."
    $handler=[Net.Http.HttpClientHandler]::new()
    $handler.AllowAutoRedirect=$false
    $handler.UseCookies=$false
    $client=[Net.Http.HttpClient]::new($handler)
    $client.Timeout=[TimeSpan]::FromSeconds(10)
    try{
        $request=[Net.Http.HttpRequestMessage]::new([Net.Http.HttpMethod]::Head,$library.artwork)
        $response=$client.SendAsync($request).GetAwaiter().GetResult()
        if(!$response.IsSuccessStatusCode -or $response.Content.Headers.ContentType.MediaType -notlike 'image/*'){throw 'Artwork header unavailable.'}
        "PASS artwork HEAD $([int]$response.StatusCode) $($response.Content.Headers.ContentType.MediaType)."
    }finally{
        if($response){$response.Dispose()}
        if($request){$request.Dispose()}
        $client.Dispose()
    }
    $item=Get-PzMarketItem '2282429356'
    if($item.workshopId -notin $metadata.workshopId -or !$item.mods.Count -or !$item.dependencies.Count){
        throw "Dependent item unavailable or incomplete. $($item.warnings -join ' ')"
    }
    "PASS Steam details $($item.workshopId) IDs $($item.mods.id -join ',') requires $($item.dependencies -join ',')."
    return
}
. "$PSScriptRoot\PzChanges.ps1"
. "$PSScriptRoot\PzWorkshop.ps1"
. "$PSScriptRoot\PzImport.ps1"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$PSScriptRoot\Host\bin\Portable\Ecc.ProfileTypes.dll"))
$fixture=LocalPath "$PSScriptRoot\pz10-$([guid]::NewGuid().ToString('N'))"
$Root=$fixture
$game="$fixture\G"
$cache="$game\cache"
$workshop="$game\steamapps\workshop\content\108600"
$ini="$cache\Server\demo.ini"
$saved="$fixture\Profiles\TEST.json"
$utf8=[Text.UTF8Encoding]::new($false)
$profile=@{Prefix='TEST';KnownGame='ProjectZomboid';GameName='Project Zomboid';FolderPath=$game;ServerName='demo'
    ProcessName='ProjectZomboid64';ConfigRoot="$cache\Server";LaunchArgs='-servername demo -cachedir cache'
    EccDesktop=@{config='cache\Server\demo.ini'}}
$script:blocked=0
function Local([string]$Path){
    $full=LocalPath $Path
    if(!$full.StartsWith("$fixture\",[StringComparison]::OrdinalIgnoreCase)){throw 'Unexpected path outside fixture.'}
    return $full
}
function Write-PzFixture([string]$Path,[string]$Text){
    $path=Local $Path
    $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path,$Text,$utf8)
}
function Assert-PzRejected([scriptblock]$Action,[string]$Message){
    $before=(Get-FileHash -LiteralPath $ini).Hash
    try{$null=& $Action}
    catch{
        if($_.Exception.Message -notmatch $Message){throw}
        if((Get-FileHash -LiteralPath $ini).Hash -ne $before){throw 'Refusal modified the INI.'}
        $script:blocked++
        return
    }
    throw "Expected refusal matching $Message"
}
function Invoke-PzWorker([hashtable]$Payload,[switch]$Spawner){
    $worker=if($Spawner){'CommandCatalog.ps1'}else{'GameToolsBridge.ps1'}
    $Payload.prefix='TEST'
    $Payload.profileRevision=(Get-FileHash -LiteralPath $saved).Hash
    $info=[Diagnostics.ProcessStartInfo]::new()
    $info.FileName=Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
    $info.Arguments='-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "'+$PSScriptRoot+'\'+$worker+'" -Root "'+$fixture+'"'
    $info.UseShellExecute=$false
    $info.WorkingDirectory=$fixture
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=$utf8
    $process=[Diagnostics.Process]::Start($info)
    try{
        $json=$utf8.GetBytes(($Payload|ConvertTo-Json -Depth 8 -Compress))
        $process.StandardInput.BaseStream.Write($json,0,$json.Length)
        $process.StandardInput.Close()
        $read=$process.StandardOutput.ReadToEndAsync()
        if(!$process.WaitForExit(90000)){$process.Kill();throw 'PZ fixture worker timed out.'}
        $reply=ConvertFrom-Json -InputObject $read.GetAwaiter().GetResult()
        if($process.ExitCode -or !$reply.ok){throw "PZ fixture worker failed. $($reply.error)"}
        if(($reply.work|ConvertTo-Json -Depth 5) -match 'pz10-|FixturePlayer|demo.ini'){throw 'Private values in worker timing.'}
        return $reply.result
    }finally{$process.Dispose()}
}
function New-PzArchive([string]$Dependency){
    $archive="$fixture\import.zip"
    if([IO.File]::Exists($archive)){[IO.File]::Delete($archive)}
    $zip=[IO.Compression.ZipFile]::Open($archive,'Create')
    try{
        $items=@{'Local/42/mod.info'="id=LocalMod`nname=Local mod`nrequire=$Dependency"
            'Local/42/media/scripts/items.txt'='module Local { item Flask { DisplayName = "Local Flask", } }'}
        foreach($key in $items.Keys){
            $writer=[IO.StreamWriter]::new($zip.CreateEntry($key).Open())
            try{$writer.Write($items[$key])}finally{$writer.Dispose()}
        }
    }finally{$zip.Dispose()}
}
try{
    $initial="; keep comments`r`nMods=`r`nWorkshopItems=`r`nMaxPlayers=17`r`nPublicName=FixturePlayer`r`n"
    Write-PzFixture $ini $initial
    Write-PzFixture $saved ($profile|ConvertTo-Json -Depth 4)
    $profileHash=(Get-FileHash -LiteralPath $saved).Hash
    $selection=@(foreach($n in 1..450){
        $id="Fixture$n"
        $wid=[string](8100000000L+$n)
        $dir="$workshop\$wid\mods\F$n\42"
        $dependency=if($n -eq 2){"`nrequire=Fixture1"}else{''}
        Write-PzFixture "$dir\mod.info" "id=$id`nname=Test $n$dependency"
        if($n -eq 1){
            Write-PzFixture "$dir\media\scripts\definitions.txt" 'module D10 { item Lamp { DisplayName = "Fixture Lamp", } item Hidden { Hidden = true, } vehicle Truck { part Engine { } } }'
        }
        @{id=$id;workshopId=$wid}
    })
    $inv=Get-PzInventory $profile $game
    if(!$inv.complete -or $inv.metadata -ne 450 -or $inv.mods.Count -ne 450){throw 'Incomplete 450-mod discovery.'}
    $single=@{op='Enable';workshopId=$selection[1].workshopId;modId='Fixture2';configHash=$inv.configHash}
    Assert-PzRejected {Set-PzMod $inv $single} 'requires'
    $enable=@{operation='PzMod';op='Enable';configHash=$inv.configHash;selection=$selection}
    $changed=Invoke-PzWorker $enable
    if($changed.backupName -or [IO.Directory]::GetFiles("$cache\Server").Count -ne 1){throw 'Unexpected INI backup.'}
    $after=[IO.File]::ReadAllText($ini)
    if(([regex]::Matches($after,'\\Fixture\d+')).Count -ne 450 -or $after -notmatch '8100000450' -or
       !$after.EndsWith("MaxPlayers=17`r`nPublicName=FixturePlayer`r`n")){throw 'Bulk or settings mismatch.'}
    Assert-PzRejected {Set-PzMod $inv $enable} 'INI changed'
    $inv=(Invoke-PzWorker @{operation='Inspect'}).pz
    if(@($inv.mods|Where-Object {$_.enabled -and $_.installed -and $_.subscribed}).Count -ne 450){throw 'Cold inventory missed mods.'}
    $scan=Invoke-PzWorker @{operation='Catalog';tab='Modded';modKind='';build='42.0';offset=0} -Spawner
    if($scan.details.found -ne 450 -or $scan.details.enabled -ne 450 -or $scan.total -ne 2 -or
       $scan.entries.command -notcontains '/additem "{player}" "D10.Lamp" {quantity}' -or
       $scan.entries.command -notcontains '/addvehicle "D10.Truck" "{player}"'){throw 'Modded spawner catalog mismatch.'}
    $preview=@{op='PreviewImport';importPath="$fixture\import.zip";configHash=$inv.configHash}
    New-PzArchive 'MissingDependency'
    if($LinkFixtures){
        $alias="$fixture\linked.zip"
        $null=New-Item -ItemType HardLink -Path $alias -Target $preview.importPath
        try{Assert-PzRejected {Import-PzLocal $profile $game $inv $preview -EccRoot $fixture} 'Linked archives'}
        finally{[IO.File]::Delete($alias)}
    }
    $review=Import-PzLocal $profile $game $inv $preview -EccRoot $fixture
    $import=@{op='Import';importPath=$preview.importPath;importHash=$review.importHash;modIds=@('LocalMod');configHash=$inv.configHash}
    Assert-PzRejected {Import-PzLocal $profile $game $inv $import -EccRoot $fixture} 'required mod'
    if([IO.Directory]::Exists("$cache\mods\Local")){throw 'Failed import left its target.'}
    New-PzArchive 'Fixture1'
    Assert-PzRejected {Import-PzLocal $profile $game $inv $import -EccRoot $fixture} 'changed'
    $import.importHash=(Import-PzLocal $profile $game $inv $preview -EccRoot $fixture).importHash
    $localChange=Import-PzLocal $profile $game $inv $import -EccRoot $fixture
    if($localChange.backupName -or [IO.Directory]::GetFiles("$cache\Server").Count -ne 1){throw 'Unexpected import backup.'}
    $inv=Get-PzInventory $profile $game
    if(!($inv.mods|Where-Object {$_.id -eq 'LocalMod' -and $_.installed -and $_.enabled -and !$_.workshopId})){throw 'Local import absent.'}
    $disable=@{op='Disable';configHash=$inv.configHash;selection=$selection}
    Assert-PzRejected {Set-PzMod $inv $disable} 'requires'
    $disable.selection=$selection+@(@{id='LocalMod';workshopId=''})
    $null=Set-PzMod $inv $disable
    $inv=Get-PzInventory $profile $game
    if(@($inv.mods|Where-Object enabled).Count -or @($inv.mods|Where-Object subscribed).Count -ne 450){throw 'Bulk disable lost subscriptions.'}
    $add=@{configHash=$inv.configHash;modIds=@('External')}
    $external=@(@{id='External';versions=@('42');requires=@()})
    Assert-PzRejected {Add-PzSelection $inv $add $external '18446744073709551616'} 'Invalid Workshop'
    $duplicate=@{configHash=$inv.configHash;modIds=@('External','External')}
    Assert-PzRejected {Add-PzSelection $inv $duplicate $external '9100000001'} 'only once'
    $added=Add-PzSelection $inv $add $external '9100000001'
    $cold=(Invoke-PzWorker @{operation='Inspect'}).pz
    if($added.message -notmatch 'next Steam-enabled start' -or !($cold.mods|Where-Object {$_.workshopId -eq '9100000001' -and $_.subscribed -and !$_.installed}) -or
       !($cold.mods|Where-Object {$_.id -eq 'External' -and $_.enabled -and !$_.installed}) -or
       !($cold.mods|Where-Object {$_.id -eq 'LocalMod' -and $_.installed -and !$_.enabled})){throw 'Configured and acquired states confused.'}
    $beforeInvalid=[IO.File]::ReadAllText($ini)
    Write-PzFixture $ini ($beforeInvalid.Replace('9100000001','18446744073709551616'))
    $invalid=Get-PzInventory $profile $game
    if($invalid.complete -or !($invalid.warnings -match 'invalid Steam ID')){throw 'Malformed subscription accepted.'}
    $single.configHash=$invalid.configHash
    Assert-PzRejected {Set-PzMod $invalid $single} 'scan warnings'
    Write-PzFixture $ini $beforeInvalid
    if($profileHash -ne (Get-FileHash -LiteralPath $saved).Hash -or [IO.Directory]::GetDirectories($cache,'.ecc-pz-*').Length){throw 'Profile changed or staging left behind.'}
    if(!$script:eccWork['Set-PzMod'].calls -or !$script:eccWork['Import-PzLocal'].errors -or !$script:eccWork['Get-PzInventory'].calls){throw 'Worker diagnostics missing.'}
    "PASS 450 Workshop IDs, bulk enable/451 disable, cold worker settings, local ZIP import and rollback, two spawner templates, no INI backups, configured-only subscription, $script:blocked negative checks. No Steam or game started."
}finally{
    if([IO.Path]::GetDirectoryName($fixture) -eq $PSScriptRoot -and [IO.Path]::GetFileName($fixture) -match '^pz10-[a-f0-9]{32}$' -and
       [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete((LocalPath $fixture),$true)}
}
