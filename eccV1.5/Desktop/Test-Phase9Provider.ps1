# Synthetic CurseForge API and binary streams. No credentials or network calls.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\Test-Phase9Worker.ps1"
foreach($unit in 'WorkerTiming','LocalGuards','ModStaging','ModTransaction','ModProvider'){. "$PSScriptRoot\$unit.ps1"}
Add-Type -AssemblyName System.IO.Compression
$base=LocalPath "$PSScriptRoot\Host\obj\provider-$([guid]::NewGuid().ToString('N'))"
$gameDir="$base\Games\MC"
$script:db=@{}
$script:files=@{}
$script:binary=@{}
$script:interrupted=''
$script:deny=$false
$script:halt=$false
$script:progress=0
$policy=@{
    EccRoot=$base;Prefix='MC';Revision=('A'*64);CanApply={!$script:deny};Cancelled={$script:halt}
    Progress={param($label,$done,$total) $script:progress++}
    Api=@{GameId=70216;ClassId=9137}
    ApiFixture={
        param($route)
        if($route -eq 'mods/1/files/12/changelog'){return @{data='<p>Added tools &amp; paths</p><script>unsafe()</script>'}}
        if($route -match '^categories\?gameId=70216'){return @{data=@(@{id=998;slug='modpacks';gameId=70216})}}
        if($route -match '^mods/search\?gameId=432&classId=4471&slug=server-demo&'){return @{data=@($script:db['4']);pagination=@{totalCount=1}}}
        if($route -match '^mods/(\d+)$'){return @{data=$script:db[$Matches[1]]}}
        if($route -match '^mods/(\d+)/files/(\d+)$'){return @{data=$script:files[$Matches[2]]}}
        if($route -match '^mods/(\d+)/files\?'){
            $idNumber=[int]$Matches[1]
            return @{data=@($script:files.Values|Where-Object modId -eq $idNumber)}
        }
        throw 'Unrecognized request.'
    }
    DownloadFixture={
        param($release)
        if($script:blockedFile -and $script:blockedFile -eq $release.id){throw 'Distribution-restricted file requested from CDN'}
        $blob=$script:binary["$($release.id)"]
        if($script:interrupted -eq "$($release.id)"){
            # A real stream ends early after one dependency was already staged.
            $listener=[Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback,0)
            $script:receiver=[Net.Sockets.TcpClient]::new()
            try{
                $listener.Start()
                $script:receiver.Connect($listener.LocalEndpoint)
                $sender=$listener.AcceptTcpClient()
                try{$sender.GetStream().Write($blob,0,$blob.Length-1)}finally{$sender.Dispose()}
                $read=$script:receiver.GetStream()
                $read.ReadTimeout=5000
                return $read
            }finally{$listener.Stop()}
        }
        return [IO.MemoryStream]::new($blob)
    }
}
function Add-Release([int]$Project,[int]$Number,[string]$Name,[string]$Entry='fabric.mod.json',[int]$GameId=432,[int]$ClassId=6,[string]$Body=''){
    if(!$Body){$Body='{"id":"fixture'+$Project+'","version":"1"}'}
    $buffer=[IO.MemoryStream]::new()
    $zip=[IO.Compression.ZipArchive]::new($buffer,'Create',$true)
    $writer=[IO.StreamWriter]::new($zip.CreateEntry($Entry).Open())
    $writer.Write($Body)
    $writer.Dispose()
    $zip.Dispose()
    $bytes=$buffer.ToArray()
    $buffer.Dispose()
    $script:binary["$Number"]=$bytes
    $sha=[Security.Cryptography.SHA1]::Create()
    try{$digest=[BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')}finally{$sha.Dispose()}
    $script:db["$Project"]=@{id=$Project;gameId=$GameId;classId=$ClassId;name="Example $Project";allowModDistribution=$true}
    $script:files["$Number"]=@{id=$Number;modId=$Project;gameId=$GameId;fileName=$Name;fileLength=$bytes.Length;fileDate='2025-01-01';releaseType=1
        displayName="Release $Number";isAvailable=$true;hashes=@(@{algo=1;value=$digest});downloadUrl="https://edge.forgecdn.net/files/1/2/$Name"
        gameVersions=@('1.21.1','Fabric');dependencies=@()}
}
function Run-ModFixture($Data,[string]$Game='Minecraft'){
    Invoke-EccModProvider $Data $policy $Game $gameDir @{}
}
function Assert-Failure($Action,$Pattern){
    try{$null=& $Action}catch{if($_.Exception.Message -notmatch $Pattern){throw};return}
    throw "Expected failure matching $Pattern"
}
function Invoke-WorkerProbe($Action,$Id){
    $req=@{prefix='MC';operation='Mod';op=$Action;transactionId=$Id;profileRevision=$policy.Revision}
    $raw=Invoke-GameFixtureWorker $req $base
    $response=$raw|ConvertFrom-Json
    if(!$response.ok -or !$response.work.'Invoke-EccModProvider'){throw "Worker test failed. $($response.error)"}
    return $response.result
}
try{
    $null=[IO.Directory]::CreateDirectory("$base\Profiles")
    $null=[IO.Directory]::CreateDirectory("$gameDir\mods")
    $definition=@{Prefix='MC';KnownGame='Minecraft';GameName='Minecraft';FolderPath=$gameDir;ProcessName='java';ExePath='java.exe'}
    [IO.File]::WriteAllText("$base\Profiles\MC.json",($definition|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
    $policy.Revision=Get-EccModHash "$base\Profiles\MC.json"
    foreach($url in 'https://edge.forgecdn.net.invalid/','http://mediafilez.forgecdn.net/','https://name@edge.forgecdn.net/','https://localhost:8080/test'){
        Assert-Failure {Resolve-ModDownloadUri $url} 'approved'
    }
    $null=Resolve-ModDownloadUri 'https://mediafilez.forgecdn.net/files/1/2/demo.jar'
    Add-Release 1 11 core.jar
    Add-Release 2 21 lib.jar
    Add-Release 3 31 extra.jar
    $script:files['11'].dependencies=@(@{modId=2;relationType=3},@{modId=3;relationType=2})
    $request=@{op='Plan';targets=@(@{projectId='1';fileId='11'});loader='Fabric';gameVersion='1.21.1'}
    $plan=(Run-ModFixture $request).plan
    if(!$plan.ok -or ($plan.changes.fileId -join ',') -ne '21,11' -or $plan.optional[0].projectId -ne '3'){throw "Dependency ordering failed. $($plan.issues)"}
    if((Run-ModFixture ($request+@{optional=@('3')})).plan.changes.Count -ne 3){throw 'Optional dependency missing.'}
    $script:files['21'].dependencies=@(@{modId=1;relationType=5})
    if((Run-ModFixture $request).plan.issues -notmatch 'conflict'){throw 'Conflict not detected.'}
    $script:files['21'].dependencies=@(@{modId=1;relationType=3})
    if((Run-ModFixture $request).plan.issues -notmatch 'Circular'){throw 'Cycle not detected.'}
    $script:files['21'].dependencies=@()
    $manual="$gameDir\mods\core.jar"
    [IO.File]::WriteAllText($manual,'manual')
    if((Run-ModFixture $request).plan.ok){throw 'Manual conflict not detected.'}
    [IO.File]::Delete($manual)
    $request.op='Apply'
    $request.token=$plan.token
    $policy.Revision='F'*64
    Assert-Failure {Run-ModFixture $request} 'changed'
    $policy.Revision=Get-EccModHash "$base\Profiles\MC.json"
    $script:deny=$true
    Assert-Failure {Run-ModFixture $request} 'profile|stopped|lease'
    $script:deny=$false
    $script:halt=$true
    Assert-Failure {Run-ModFixture $request} 'cancel'
    $script:halt=$false
    $script:interrupted='11'
    try{Assert-Failure {Run-ModFixture $request} 'Incomplete transfer'}finally{if($script:receiver){$script:receiver.Dispose()}}
    $script:interrupted=''
    if([IO.Directory]::GetFileSystemEntries("$gameDir\mods").Length -or [IO.Directory]::GetFileSystemEntries("$base\Requirements\Downloads\ModStaging").Length){throw 'Partial transfer left files.'}
    $savedProgress=$policy.Progress
    $policy.Progress={param($label) if($label -eq 'Downloading files'){[IO.File]::WriteAllText("$manual.disabled",'manual copy')}}
    Assert-Failure {Run-ModFixture $request} 'disabled copy appeared'
    if((Test-Path $manual) -or (Test-Path "$gameDir\mods\lib.jar") -or [IO.File]::ReadAllText("$manual.disabled") -ne 'manual copy'){throw 'Disabled copy changed during download'}
    [IO.File]::Delete("$manual.disabled")
    $policy.Progress=$savedProgress
    $first=Run-ModFixture $request
    if(!$first.transactionId -or !(Test-Path $manual) -or !(Test-Path "$gameDir\mods\lib.jar") -or !$script:progress){throw 'Install failed.'}
    Add-Release 1 12 core-next.jar
    Add-Release 2 22 lib.jar -Body '{"id":"fixture2","version":"2"}'
    $script:files['12'].dependencies=@(@{modId=2;relationType=3})
    $single=@{targets=@(@{projectId='1';fileId='12'});op='Plan';loader='Fabric';gameVersion='1.21.1'}
    $single.token=(Run-ModFixture $single).plan.token
    $single.op='Apply'
    $policy.Progress={param($label) if($label -eq 'Downloading files'){[IO.File]::AppendAllText("$gameDir\mods\lib.jar",'changed')}}
    Assert-Failure {Run-ModFixture $single} 'required installed mod changed'
    if(!(Test-Path $manual) -or (Test-Path "$gameDir\mods\core-next.jar")){throw 'Dependency drift caused partial upgrade'}
    [IO.File]::WriteAllBytes("$gameDir\mods\lib.jar",$script:binary['21'])
    $policy.Progress=$savedProgress
    $request.targets=@(@{projectId=1},@{projectId=2})
    $request.op='Plan'
    $script:files['11'].releaseType=2
    $script:files['11'].fileDate='2025-01-02'
    if((Run-ModFixture $request).plan.ok){throw 'Implicit downgrade allowed.'}
    $script:files['11'].fileDate='2024-12-31'
    $next=(Run-ModFixture $request).plan
    if(!$next.ok -or $next.changes.Count -ne 2 -or $next.changes.action -contains 'install'){throw "Update failed. $($next.issues)"}
    $upgrade=$next.changes|Where-Object projectId -eq '1'
    if($upgrade.changelog -ne 'Added tools & paths' -or $upgrade.priorFileId -ne '11' -or $upgrade.addedRequired.Count -or $upgrade.removedRequired.Count){throw 'Release notes or unchanged requirements failed.'}
    $request.op='Apply'
    $request.token=$next.token
    $updated=Run-ModFixture $request
    $history=Invoke-WorkerProbe History
    if($history.history.Count -ne 2 -or $history.history[1].CanRestore -or (Test-Path $manual)){throw 'Superseded install or rename failed.'}
    $null=Invoke-WorkerProbe Restore $updated.transactionId
    if(!(Test-Path $manual) -or (Test-Path "$gameDir\mods\core-next.jar")){throw 'Worker restore failed.'}
    $script:db['1'].allowModDistribution=$false
    $script:files['12'].dependencies=@(@{modId=3;relationType=3})
    $script:blockedFile=12
    $localRequest=@{op='Plan';targets=@(@{projectId=1;fileId=12});gameVersion='1.21.1';loader='Fabric';manual=$true}
    $local="$base\owned-copy.jar"
    $policy.ManualJar=$local
    [IO.File]::WriteAllBytes($local,$script:binary['12'])
    $versions=(Run-ModFixture @{op='Versions';projectId=1;gameVersion='1.21.1';loader='Fabric'}).versions
    if(!($versions|Where-Object {$_.id -eq '12' -and $_.manual -and !$_.available})){throw 'Missing local import action'}
    if((Run-ModFixture ($localRequest+@{packs=$true})).plan.ok){throw 'Manual client pack accepted.'}
    $manualPlan=(Run-ModFixture $localRequest).plan
    if(!$manualPlan.ok -or $manualPlan.changes.Count -ne 2 -or !$manualPlan.changes[1].manual -or $manualPlan.changes[0].manual -or
       $manualPlan.changes[1].addedRequired[0] -ne '3' -or $manualPlan.changes[1].removedRequired[0] -ne '2' -or
       ($manualPlan|ConvertTo-Json -Depth 8) -match 'owned-copy'){throw "Local preview or dependency comparison failed $($manualPlan.issues)"}
    $localRequest.op='Apply'
    $localRequest.token=$manualPlan.token
    $corrupt=$script:binary['12'].Clone()
    $corrupt[0]=$corrupt[0] -bxor 1
    [IO.File]::WriteAllBytes($local,$corrupt)
    Assert-Failure {Run-ModFixture $localRequest} 'checksum'
    if((Test-Path "$gameDir\mods\extra.jar") -or !(Test-Path $manual)){throw 'Changed local file caused partial writes'}
    [IO.File]::WriteAllBytes($local,$script:binary['12'])
    $manualInstall=Run-ModFixture $localRequest
    if(!(Test-Path "$gameDir\mods\extra.jar") -or (Get-EccModHash "$gameDir\mods\core-next.jar") -ne (Get-EccModHash $local)){throw 'Local deployment failed.'}
    $localRequest.op='Plan'
    if((Run-ModFixture $localRequest).plan.ok){throw 'Repeated local import was accepted.'}
    $null=Run-ModFixture @{op='Restore';transactionId=$manualInstall.transactionId}
    if(!(Test-Path $manual) -or (Test-Path "$gameDir\mods\extra.jar") -or !(Test-Path $local)){throw 'Local restore failed.'}
    foreach($title in 'Minecraft','Hytale'){
        if($title -eq 'Minecraft'){$pidKey=4;$gid=432;$cls=4471}else{$pidKey=5;$gid=70216;$cls=998;$policy.Prefix='HY';$gameDir="$base\Games\HY";$null=[IO.Directory]::CreateDirectory($gameDir)}
        Add-Release $pidKey 41 client.zip manifest.json $gid $cls
        Add-Release $pidKey 42 server.zip 'config/server.properties' $gid $cls
        $pack=@{op='Plan';targets=@(@{projectId=$pidKey;fileId=41});packs=$true}
        if((Run-ModFixture $pack $title).plan.ok){throw 'Client pack was accepted.'}
        $script:files['41'].serverPackFileId=42
        $script:files['42'].isServerPack=$true
        $script:files['41'].isServerPack=$true
        $pack.token=(Run-ModFixture $pack $title).plan.token
        $pack.op='Apply'
        Assert-Failure {Run-ModFixture $pack $title} 'client pack layout'
        $pack.op='Plan'
        $script:files['41'].isServerPack=$false
        if($title -eq 'Minecraft'){
            $instance=Join-Path $gameDir 'minecraftinstance.json'
            [IO.File]::WriteAllText($instance,'{"installedModpack":{"name":"Demo","addonID":4,"fileID":41,"version":"1.0"}}')
            Add-Release 4 43 newer.zip 'config/server.properties' 432 4471
            $script:files['43'].isServerPack=$true
            $script:files['43'].fileDate='2025-03-01'
            $compare=@{op='Versions';projectId=4;packs=$true}
            $report=Run-ModFixture $compare
            if($report.comparison -notmatch 'Newer stable' -or @($report.versions|Where-Object comparison -eq 'Recorded release').Count -ne 2 -or
              ($report.versions|Where-Object id -eq '43').comparison -ne 'Newer release'){throw 'Paired release comparison failed.'}
            $script:files['43'].isAvailable=$false
            if((Run-ModFixture $compare).comparison -match 'Newer stable'){throw 'Unavailable update was advertised.'}
            $script:files['43'].isAvailable=$true
            $script:files['43'].releaseType=2
            if((Run-ModFixture $compare).comparison -match 'Newer stable'){throw 'Beta advertised as stable.'}
            [IO.File]::WriteAllText($instance,'{"installedModpack":{"name":"Demo","addonID":99,"fileID":41}}')
            if((Run-ModFixture $compare).comparison -notmatch 'Different CurseForge project'){throw 'Mismatched project accepted.'}
            [IO.File]::Delete($instance)
            $script:files.Remove('43')
        }
        if($title -eq 'Minecraft' -and (Run-ModFixture @{op='Search';query='https://www.curseforge.com/minecraft/modpacks/server-demo';packs=$true}).items[0].id -ne '4'){throw 'Pack URL lookup failed.'}
        if(!(Run-ModFixture @{op='Versions';projectId=$pidKey;packs=$true} $title).versions.Count){throw 'Pack versions missing.'}
        $review=(Run-ModFixture $pack $title).plan
        if(!$review.ok -or $review.changes[0].fileId -ne '42'){throw "Linked server pack missing. $($review.issues)"}
        $pack.op='Apply'
        $pack.token=$review.token
        $published=Run-ModFixture $pack $title
        if(!(Test-Path "$gameDir\ECC-ServerPacks\$pidKey\config\server.properties")){throw 'Pack target missing.'}
        $pack.op='Plan'
        if((Run-ModFixture $pack $title).plan.ok){throw 'Pack overwrite allowed.'}
        $null=Run-ModFixture @{op='Restore';transactionId=$published.transactionId} $title
        if(Test-Path "$gameDir\ECC-ServerPacks\$pidKey"){throw 'Pack undo failed.'}
    }
    Add-Release 6 61 hy.jar manifest.json 70216 9137 '{"Group":"Example","Name":"Example","Version":"1.0.0"}'
    $hy=@{op='Plan';targets=@(@{projectId=6;fileId=61});gameVersion='1.21.1'}
    $script:db['6'].allowModDistribution=$false
    if((Run-ModFixture $hy Hytale).plan.ok){throw 'Publisher restriction ignored.'}
    $script:blockedFile=61
    [IO.File]::WriteAllBytes($local,$script:binary['61'])
    $manualHy=$hy+@{manual=$true}
    $manualHy.token=(Run-ModFixture $manualHy Hytale).plan.token
    $manualHy.op='Apply'
    $installHy=Run-ModFixture $manualHy Hytale
    if((Get-EccModHash "$gameDir\mods\hy.jar") -ne (Get-EccModHash $local)){throw 'Hytale manual JAR mismatch'}
    $null=Run-ModFixture @{op='Restore';transactionId=$installHy.transactionId} Hytale
    $script:blockedFile=$null
    if(!$script:eccWork.'Verify-LocalModJar'.errors -or !$script:eccWork.'Verify-LocalModJar'.ms){throw 'Missing manual verification diagnostics'}
    'PASS local JAR import on both games, checksum refusal, release notes and dependency changes, no restricted CDN request, rollback and timing.'
    $script:db['6'].allowModDistribution=$true
    $hy.token=(Run-ModFixture $hy Hytale).plan.token
    $hy.op='Apply'
    $null=Run-ModFixture $hy Hytale
    if(!(Test-Path "$gameDir\mods\hy.jar")){throw 'Hytale JAR missing.'}
    if($script:eccWork.'Assert-ModInstallState'.errors -lt 2 -or !$script:eccWork.'Assert-ModJar'.ms){throw 'Missing publication or descriptor timing'}
    'PASS provider fixtures, interrupted transfer cleanup, disabled copy and dependency drift, bulk updates, worker restore, Minecraft and Hytale JARs and linked server packs.'
}finally{
    if([IO.Directory]::Exists($base) -and [IO.Path]::GetDirectoryName($base) -eq (Resolve-Path "$PSScriptRoot\Host\obj").Path -and [IO.Path]::GetFileName($base) -match '^provider-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $base -Recurse -Force
    }
}
