#Requires -PSEdition Desktop
# Read-only launch validation with inert files. Never invoke a launcher or run the worker loop.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\LocalGuards.ps1"
[void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$PSScriptRoot\Host\bin\Portable\Ecc.ProfileTypes.dll"))
Import-Module "$PSScriptRoot\..\Modules\ProfileManager.psm1" -DisableNameChecking
$parse=$null
$ast=[Management.Automation.Language.Parser]::ParseFile("$PSScriptRoot\ServerBridge.ps1",[ref]$null,[ref]$parse)
if($parse){throw $parse[0]}
. ([scriptblock]::Create($ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'LoadProfile'},$true).Extent.Text))
$base=LocalPath "$PSScriptRoot\Host\obj"
$root=(New-Item -ItemType Directory -Path (Join-Path $base ('client-check-'+[guid]::NewGuid().ToString('N')))).FullName
try{
    $null=New-Item -ItemType Directory -Path "$root\Profiles"
    $cases=@(
        @('Valheim','valheim.exe','valheim_server.exe'),
        @('7DaysToDie','7DaysToDie.exe','7DaysToDieServer.exe'),
        @('Palworld','Palworld.exe','PalServer.exe'),
        @('Satisfactory','FactoryGame.exe','FactoryServer.exe'),
        @('ProjectZomboid','ProjectZomboid64.exe','StartServer64.bat'),
        @('Minecraft','MinecraftLauncher.exe','server.jar'),
        @('Hytale','HytaleClient.exe','Server\HytaleServer.jar'),
        @('SPT','SPT.Launcher.exe','SPT_Runtime\SPT.Server.exe'),
        @('SPT','EscapeFromTarkov.exe','SPT.Server.exe'),
        @('Terraria','Terraria.exe','TerrariaServer.exe'),
        @('Rust','RustClient.exe','RustDedicated.exe'),
        @('Ark','ShooterGame.exe','ShooterGameServer.exe'),
        @('Ark','ArkAscended.exe','ArkAscendedServer.exe'))
    foreach($item in $cases){
        $game,$client,$server=$item
        $folder=(New-Item -ItemType Directory -Path "$root\$game-$client").FullName
        [IO.File]::WriteAllText("$folder\$client",'fixture')
        $p=@{GameName=$game;KnownGame=$game;Prefix='TEST';FolderPath=$folder;Executable=$server}
        foreach($file in @($server,$client,'bad.bat')){
            $p.Executable=$file
            if($file -eq 'bad.bat'){
                [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName("$folder\$server"))
                [IO.File]::WriteAllText("$folder\$server",'fixture')
                [IO.File]::WriteAllText("$folder\bad.bat",'start "" "'+$client+'"')
            }
            [IO.File]::WriteAllText("$root\Profiles\Test.json",($p|ConvertTo-Json))
            $revision=[Ecc.ConfigFiles]::Read("$root\Profiles\Test.json",$null).Hash
            try{LoadProfile TEST $revision;throw "Unexpected approval for $game $file"}
            catch{if($_.Exception.Message -notlike '*player client*'){throw}}
        }
        Assert-EccDesktopServerFiles $folder $server $game {param($path) LocalPath $path}
    }
    "PASS $($cases.Count) saved client folders, executables and wrong BAT files rejected. Mixed server installations accepted."
}finally{
    $path=(Resolve-Path -LiteralPath $root).ProviderPath
    if((Split-Path $path) -eq $base -and (Split-Path $path -Leaf) -match '^client-check-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $path -Recurse -Force
    }
}
