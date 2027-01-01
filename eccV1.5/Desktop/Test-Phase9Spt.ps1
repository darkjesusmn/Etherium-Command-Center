# Offline SPT archive handling, no executables launched or provider requests.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
. "$PSScriptRoot\SptMods.ps1"
$source=Get-Content "$PSScriptRoot\GameToolsBridge.ps1" -Raw
. ([scriptblock]::Create([regex]::Match($source,'(?ms)^function Refuse.*?(?=^function Lookup)').Value))
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$fixture=Join-Path $PSScriptRoot ('ecc-phase9-spt-'+[guid]::NewGuid().ToString('N'))
$game="$fixture\Games\Modded"
$runtime="$game\SPT_Runtime"
$plugins="$game\BepInEx\plugins"
$profile=@{FolderPath=$game}
$policy=@{Prefix='Test';Revision='B'*64;EccRoot=$fixture;CanApply={$true};SptConstraint='4.1.x';Name='SPT example'}
function Write-SptFixture($path,$content='fixture'){
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path,$content)
}
function New-SptFixtureArchive([int]$number,[string[]]$paths){
    $path="$fixture\10-$number.zip"
    $zip=[IO.Compression.ZipFile]::Open($path,'Create')
    try{
        foreach($entry in $paths){
            $writer=[IO.StreamWriter]::new($zip.CreateEntry($entry).Open())
            try{$writer.Write($entry)}finally{$writer.Dispose()}
        }
    }finally{$zip.Dispose()}
    $policy.Digest=Get-EccModHash $path
}
function Read-SptFixture($number){
    (Invoke-SptMods @{op='PreviewInstall';modId=10;versionId=$number} $profile $fixture $policy).preview
}
function Install-SptFixture($number,$token,$confirmed=$true){
    Invoke-SptMods @{op='Install';modId=10;versionId=$number;previewToken=$token;confirmClient=$confirmed} $profile $fixture $policy
}
function Assert-SptBlocked($action,$message){
    try{$null=& $action}
    catch [IO.InvalidDataException]{
        if($_.Exception.Message -notmatch $message){throw}
        $script:blocked++
        return
    }
    throw "Expected a refusal matching $message"
}
$blocked=0
try{
    Write-SptFixture "$runtime\SPT.Server.exe"
    Write-SptFixture "$game\BepInEx\config\game.cfg" 'keep'
    New-SptFixtureArchive 1 @('BepInEx/plugins/Plugin.dll')
    Assert-SptBlocked {Read-SptFixture 1} 'matching SPT game client'
    Write-SptFixture "$game\EscapeFromTarkov.exe"
    Write-SptFixture "$plugins\spt\spt-core.dll"
    Write-SptFixture "$plugins\Unrelated.dll" 'preserved'
    $preview=Read-SptFixture 1
    if($preview.layout -ne 'Client' -or $preview.clientTarget -ne "$plugins\Plugin.dll" -or !$preview.versionWarning){throw 'Client preview'}
    Assert-SptBlocked {Install-SptFixture 1 $preview.token $false} 'Confirm the client'
    Write-SptFixture "$game\FikaHeadlessManager.exe"
    Assert-SptBlocked {Install-SptFixture 1 $preview.token} 'destination changed'
    $preview=Read-SptFixture 1
    if($preview.clientRole -ne 'Headless'){throw 'Expected headless client'}
    $after=Install-SptFixture 1 $preview.token
    $plugin=$after.installed|Where-Object folder -eq 'Plugin.dll'
    if(!$plugin.enabled -or !$plugin.canToggle -or $plugin.scope -ne 'Headless'){throw 'Missing installed headless DLL'}
    $manager=$after.installed|Where-Object folder -eq 'FikaHeadlessManager.exe'
    if(!$manager.protected -or $manager.canToggle -or $manager.scope -ne 'Headless' -or $manager.components[0].file -ne 'FikaHeadlessManager.exe'){
        throw 'Headless manager was missing or not protected.'
    }
    foreach($action in 'Disable','Enable'){
        $result=Invoke-SptMods @{op=$action;scope='Headless';folder='Plugin.dll'} $profile $fixture $policy
        if(($result.installed|Where-Object folder -eq 'Plugin.dll').enabled -ne ($action -eq 'Enable')){throw 'Client toggle'}
        if(Test-Path "$game\BepInEx\ECC-disabled-plugins"){throw 'SPT created a disabled folder in the game.'}
        if($action -eq 'Disable' -and ![IO.File]::Exists("$(Get-EccSptDisabled $policy.EccRoot $game SptClient)\Plugin.dll")){throw 'Disabled plugin missing from ECC.'}
        Assert-SptBlocked {Read-SptFixture 1} 'already exists'
    }
    Assert-SptBlocked {Invoke-SptMods @{op='Disable';scope='Headless';folder='spt'} $profile $fixture $policy} 'protected'
    Assert-SptBlocked {Invoke-SptMods @{op='Disable';scope='Client';folder='Plugin.dll'} $profile $fixture $policy} 'unavailable'
    Write-SptFixture "$plugins\Shared\one.dll"
    Write-SptFixture "$plugins\Shared\two.dll"
    Assert-SptBlocked {Invoke-SptMods @{op='Disable';scope='Headless';folder='Shared'} $profile $fixture $policy} 'single-plugin'
    Write-SptFixture "$plugins\Nested\main.dll"
    Write-SptFixture "$plugins\Nested\Other\second.dll"
    Assert-SptBlocked {Invoke-SptMods @{op='Disable';scope='Headless';folder='Nested'} $profile $fixture $policy} 'single-plugin'

    New-SptFixtureArchive 2 @('bundle/SPT_Runtime/user/mods/TestMod/Server.dll','bundle/BepInEx/plugins/TestPlugin/Client.dll',
        'bundle/BepInEx/plugins/TestPlugin/Assets/item.bundle','bundle/README.md')
    $preview=Read-SptFixture 2
    if($preview.layout -ne 'Mixed' -or $preview.serverFiles -ne 1 -or $preview.clientFiles -ne 2){throw 'Mixed preview'}
    $policy.Cancelled={ [IO.Directory]::Exists("$runtime\user\mods\TestMod") }
    try{$null=Install-SptFixture 2 $preview.token;throw 'Expected mixed cancellation'}catch [OperationCanceledException]{}
    if([IO.Directory]::Exists("$runtime\user\mods\TestMod") -or [IO.Directory]::Exists("$plugins\TestPlugin")){throw 'Mixed cancellation rollback'}
    $policy.Cancelled=$null
    $null=Install-SptFixture 2 $preview.token
    if(![IO.File]::Exists("$plugins\TestPlugin\Assets\item.bundle") -or ![IO.File]::Exists("$runtime\user\mods\TestMod\Server.dll")){throw 'Mixed targets'}
    New-SptFixtureArchive 3 @('SPT/user/mods/Sample/Sample.dll')
    $preview=Read-SptFixture 3
    if($preview.layout -ne 'Server' -or $preview.serverTarget -ne "$runtime\user\mods\Sample"){throw 'SPT legacy wrapper'}
    $policy.CanApply={$false}
    Assert-SptBlocked {Install-SptFixture 3 $preview.token} 'Stop the server'
    $policy.CanApply={$true}
    $null=Install-SptFixture 3 $preview.token
    New-SptFixtureArchive 4 @('Ambiguous/Some.dll')
    Assert-SptBlocked {Read-SptFixture 4} 'Ambiguous'
    New-SptFixtureArchive 5 @('BepInEx/plugins/Game.dll','BepInEx/config/Game.cfg')
    Assert-SptBlocked {Read-SptFixture 5} 'manual review'
    New-SptFixtureArchive 6 @('BepInEx/plugins/spt/Core.dll')
    Assert-SptBlocked {Read-SptFixture 6} 'protected'
    New-SptFixtureArchive 7 @('BepInEx/plugins/First.dll','BepInEx/plugins/Second.dll')
    Assert-SptBlocked {Read-SptFixture 7} 'Multiple mods'
    Assert-SptBlocked {Get-SptVersionWarning '4.1.2' '4.0.x'} 'different SPT version'
    Assert-SptBlocked {Get-SptVersionWarning '4.1.2' '4.1.1'} 'different SPT version'
    Assert-SptBlocked {Get-SptVersionWarning '4.1.2' '~4.0.1'} 'different SPT version'
    Assert-SptBlocked {Get-SptVersionWarning '4.1.2' '>=4.2.0'} 'different SPT version'
    if((Get-SptVersionWarning '4.1.2' '4.1.x') -or (Get-SptVersionWarning '4.1.2' '^4.0.0') -or
        !(Get-SptVersionWarning '4.1.2' '>=4.0')){throw 'Version status'}
    if([IO.File]::ReadAllText("$plugins\Unrelated.dll") -ne 'preserved' -or
       [IO.File]::ReadAllText("$game\BepInEx\config\game.cfg") -ne 'keep'){throw 'Unrelated changes'}
    Write-SptFixture "$game\SPT.Server.exe"
    Assert-SptBlocked {Get-EccSptRoots $profile} 'single SPT'
    "PASS SPT layouts, mixed cancellation rollback, headless, settings and $blocked blocked cases"
}finally{
    $expected=[IO.Path]::GetFullPath($fixture)
    if([IO.Path]::GetDirectoryName($expected) -eq $PSScriptRoot -and [IO.Path]::GetFileName($expected) -match '^ecc-phase9-spt-[a-f0-9]{32}$' -and [IO.Directory]::Exists($expected)){
        [IO.Directory]::Delete($expected,$true)
    }
}
