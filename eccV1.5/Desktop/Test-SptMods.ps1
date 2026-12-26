$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
. "$PSScriptRoot\SptMods.ps1"
$bridge=Get-Content "$PSScriptRoot\GameToolsBridge.ps1" -Raw
. ([scriptblock]::Create([regex]::Match($bridge,'(?ms)^function Refuse.*?(?=^function Lookup)').Value))
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$fixture=Join-Path $PSScriptRoot ('ecc-spt-'+[guid]::NewGuid())
[void][IO.Directory]::CreateDirectory($fixture)
function New-TestZip($version,$names){
    $zip=[IO.Compression.ZipFile]::Open("$fixture\1-$version.zip",'Create')
    try{
        foreach($name in $names){
            $entry=$zip.CreateEntry($name)
            if($version -eq 4){$entry.ExternalAttributes=1024}
            $writer=[IO.StreamWriter]::new($entry.Open())
            $writer.Write('fixture')
            $writer.Dispose()
        }
    }finally{$zip.Dispose()}
}
function Invoke-TestMod($op,$version=1,$folder='Example'){
    $policy=@{Prefix='SPT';Revision=('F'*64);EccRoot=$fixture;CanApply={$true}}
    $req=@{op=$op;modId=1;versionId=$version;folder=$folder}
    $savedProfile=@{FolderPath="$fixture\Games\SPT"}
    if($op -eq 'Install'){
        $policy.Digest=Get-EccModHash "$fixture\1-$version.zip"
        $req.op='PreviewInstall'
        $req.previewToken=(Invoke-SptMods $req $savedProfile $fixture $policy).preview.token
        $req.op='Install'
    }
    Invoke-SptMods $req $savedProfile $fixture $policy
}
function Assert-Rejected($op,$version,$folder='Example'){
    try{Invoke-TestMod $op $version $folder}catch [IO.InvalidDataException]{return}
    throw "Unexpected success $op $version"
}
. "$PSScriptRoot\Test-Phase9Worker.ps1"
try{
    $null=[IO.Directory]::CreateDirectory("$fixture\Games\SPT")
    [IO.File]::WriteAllText("$fixture\Games\SPT\SPT.Server.exe",'')
    if((Invoke-TestMod List).installed.Count){throw 'Initial inventory'}
    New-TestZip 1 @('user/mods/Example/package.json','user/mods/Example/sub/file')
    if(!(Invoke-TestMod Install).installed[0].enabled){throw 'Install'}
    Assert-Rejected Install 1
    Assert-Rejected Disable 1 '..'
    if((Invoke-TestMod Disable).installed[0].enabled){throw 'Disable'}
    Assert-Rejected Install 1
    if(!(Invoke-TestMod Enable).installed[0].enabled){throw 'Enable'}
    if([IO.File]::ReadAllText("$fixture\Games\SPT\user\mods\Example\sub\file") -ne 'fixture'){throw 'Content'}
    New-TestZip 2 @('Test/test.dll','Test/../../evil')
    New-TestZip 3 @('Test/test.dll','Other/file')
    New-TestZip 4 @('Test/test.dll')
    New-TestZip 5 @('Test/test.dll','Test/TEST.dll')
    foreach($id in 2..5){Assert-Rejected Install $id}
    if((Invoke-TestMod List).installed.Count -ne 1){throw 'Partial install'}
    $cache="$fixture\Requirements\Downloads\SPT\SPT"
    $game="$fixture\Games\Second"
    $saved="$fixture\Profiles\SPT.json"
    foreach($dir in $cache,"$game\SPT_Runtime","$fixture\Profiles"){[void][IO.Directory]::CreateDirectory($dir)}
    [IO.File]::WriteAllText("$game\SPT_Runtime\SPT.Server.exe",'')
    [IO.File]::WriteAllText($saved,(@{Prefix='SPT';KnownGame='SPT';ProcessName='SPT.Server';FolderPath=$game;ExePath='SPT_Runtime\SPT.Server.exe'} | ConvertTo-Json))
    $archive="$cache\1-1.zip"
    [IO.File]::Copy("$fixture\1-1.zip",$archive)
    [IO.File]::WriteAllText("$archive.json",(@{hash=(Get-FileHash $archive).Hash;name='Example';version='1.0.0';spt='4.0.0'} | ConvertTo-Json))
    foreach($op in 'List','PreviewInstall','Cancel','Install','Disable','Enable'){
        $req=@{operation='SptMod';op=$op;prefix='SPT';profileRevision=(Get-FileHash $saved).Hash;modId=1;versionId=1;folder='Example'}
        $event=$null
        if($op -in 'Cancel','Install'){
            $req.op='Install'
            $req.previewToken=$token
            $req.job=[guid]::NewGuid().ToString()
            $event=[Threading.EventWaitHandle]::new(($op -eq 'Cancel'),'ManualReset',"Local\ECC-Mod-$($req.job)")
        }
        try{
            $lines=@(Invoke-GameFixtureWorker $req $fixture)
            $reply=$lines[-1] | ConvertFrom-Json
        }finally{if($event){$event.Dispose()}}
        if(!$reply.ok){throw "$op failed $($reply.error)"}
        if($op -eq 'PreviewInstall'){
            $token=$reply.result.inventory.preview.token
            if(!$token -or $reply.result.inventory.preview.serverTarget -ne "$game\SPT_Runtime\user\mods\Example"){throw 'Missing runtime preview'}
            continue
        }
        if($op -eq 'Cancel'){
            if(!$reply.result.cancelled -or [IO.Directory]::Exists("$game\SPT_Runtime\user\mods\Example")){throw 'Cancel did not protect destination'}
            continue
        }
        if($op -eq 'Install' -and (!($lines -match '^ECC-STAGE:Staging bytes ') -or !($lines -match '^ECC-STAGE:Preparing files 2/2$'))){throw 'Missing mod stage progress'}
        $mods=$reply.result.inventory.installed
        if($op -eq 'List'){
            if($null -eq $mods -or $mods.Count){throw 'Expected empty list'}
        }elseif($mods.Count -ne 1 -or $mods[0].folder -ne 'Example' -or $mods[0].enabled -ne ($op -ne 'Disable')){
            throw "Unexpected inventory for $op"
        }
    }
    if(![IO.File]::Exists("$game\SPT_Runtime\user\mods\Example\package.json")){throw 'Missing runtime mod'}
    'SPT fixtures passed'
}finally{[IO.Directory]::Delete($fixture,$true)}
