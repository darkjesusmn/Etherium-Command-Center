#Requires -PSEdition Desktop
# Offline only. Run with Windows PowerShell 5.1 and -SampleRoot (Resolve-Path ./CleanCopies).
# Use a separate folder for each game as listed by running without arguments.
# Put a copy of any vendor BAT in that folder as launcher.bat (StartServer64.bat
# for PZ). Never supply a server installation, player lists or personal settings.
# This compares the primary config and dry-runs the managed launcher adapter.
# No owner content is executed, copied, printed, saved or passed to a child process.
[CmdletBinding(DefaultParameterSetName='Compare')]
param([Parameter(ParameterSetName='Compare')][string]$SampleRoot,
      [Parameter(ParameterSetName='Fixture')][switch]$SelfTest)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ManagedLauncher.ps1"
. "$PSScriptRoot\Credentials.ps1"
function Fail($reason){throw 'Sample requires review.'}
$base=LocalPath (Split-Path $PSScriptRoot)
$files=[ordered]@{Minecraft='server.properties';ProjectZomboid='servertest.ini';Hytale='config.json'
    '7DaysToDie'='serverconfig.xml';Palworld='PalWorldSettings.ini';Satisfactory='Game.ini';SPT='http.json';Valheim=''}
$ports=@{Minecraft='rcon.port';ProjectZomboid='RCONPort';Palworld='RCONPort';'7DaysToDie'='TelnetPort'}
function Compare-Config($folder,$game,$preset){
    if(!$files[$game]){return 'LauncherOnly'}
    if(!$folder){return 'Missing'}
    try{
        $path=[Ecc.ConfigFiles]::PathFor($folder,$files[$game])
        if(![IO.File]::Exists($path)){return 'Missing'}
        $data=[Ecc.ConfigFiles]::Read($path,$null)
        if($data.Text.Length -gt 65536 -or $data.Text -match '<!DOCTYPE'){return 'Review'}
        $model=ConvertTo-EccConfigModel $data.Text ([IO.Path]::GetExtension($path))
        if(!$model.Supported -or !$model.Editable.Count){return 'Review'}
        if(!$ports[$game]){return 'ParsedOnly'}
        $key=$ports[$game]
        $detected=(Edit-CredentialSettings $data $game @{$key=''} $false).values[$key]
        if(!$detected){return 'ParsedPortAbsent'}
        $expected=if($key -eq 'TelnetPort'){$preset.TelnetPort}else{$preset.RconPort}
        if($detected.Trim() -ceq [string]$expected){return 'PortMatches'}
        return 'PortDiffers'
    }catch{return 'Review'}
}
function Compare-Batch($folder,$game,$preset,$bat){
    if(!$folder){return 'Missing'}
    try{
        $path=[Ecc.ConfigFiles]::PathFor($folder,$bat)
        if(![IO.File]::Exists($path)){return 'Missing'}
        $sample=[Ecc.ConfigFiles]::Read($path,$null)
        $p=@{KnownGame=$game;FolderPath=$folder;Executable=$bat;EccDesktop=@{};LaunchArgs=$preset.LaunchArgs}
        $view=Invoke-DesktopLauncher $p Inspect
        if(!$view.canApply){return 'Review'}
        $generated=New-DesktopBatchText $p $sample.Text
        $exe=if($game -eq 'Hytale'){'HytaleServer.jar'}elseif($game -eq '7DaysToDie'){'7DaysToDieServer.exe'}else{$preset.Executable}
        $target=if($game -eq 'ProjectZomboid'){'"\.\\jre64\\bin\\java\.exe"\s+.*\s+zombie\.network\.GameServer'}
            elseif($exe -like '*.jar'){'java(?:\.exe)?\s+.*?-jar\s+"?(?:\.\\)?'+[regex]::Escape($exe)+'"?'}
            else{'"?(?:\.\\)?'+[regex]::Escape($exe)+'"?'}
        if($generated -notmatch ('(?im)^[ \t]*@?'+$target+'\s+')){return 'ReviewTarget'}
        return 'SupportedTarget'
    }catch{return 'Review'}
}
function Get-Comparison($root){
    foreach($game in $files.Keys){
        $bat=if($game -eq 'ProjectZomboid'){'StartServer64.bat'}else{'launcher.bat'}
        $folder=if($root){try{LocalPath ([IO.Path]::Combine($root,$game))}catch{''}}
        $preset=$catalog[$game]
        [pscustomobject]@{Game=$game;Config=$files[$game];Batch=$bat
            ConfigCheck=Compare-Config $folder $game $preset
            BatchCheck=Compare-Batch $folder $game $preset $bat}
    }
}
$catalog=@{}
if($SampleRoot -or $SelfTest){
    if($SampleRoot){
        $SampleRoot=LocalPath $SampleRoot
        if($SampleRoot.Length -le 3 -or ![IO.Directory]::Exists($SampleRoot)){throw 'Supply an existing local sample folder.'}
    }
    Import-Module "$base\Modules\ProfileManager.psm1" -DisableNameChecking
    Import-Module "$base\Modules\ConfigDocuments.psm1" -DisableNameChecking
    $defaults=ConvertTo-Hashtable -Object ([IO.File]::ReadAllText("$base\Config\DefaultProfileTemplates.json") | ConvertFrom-Json)
    foreach($preset in $defaults.Values){$catalog[(Resolve-KnownGame $preset.GameName)]=$preset}
    if($catalog.Count -ne $files.Count){throw 'Default template mapping is incomplete.'}
}
if(!$SelfTest){Get-Comparison $SampleRoot;return}
$root=LocalPath (Join-Path $base ('Backups\defaults-'+[guid]::NewGuid().ToString('N')))
try{
    $fixtures=@{Minecraft="rcon.port=25575"+[Environment]::NewLine+'rcon.password=FIXTURE_PRIVATE'
        ProjectZomboid='RCONPort=1234';Hytale='{"Password":"FIXTURE_PRIVATE"}'
        '7DaysToDie'='<ServerSettings><property name="TelnetPort" value="8081"/></ServerSettings>'
        Palworld='OptionSettings=(RCONPort=25575,AdminPassword="FIXTURE_PRIVATE")'
        Satisfactory='MaxPlayers=5';SPT='{"port":6969}'}
    foreach($game in $files.Keys){
        $dir=Join-Path $root $game
        [void][IO.Directory]::CreateDirectory($dir)
        if($files[$game]){[IO.File]::WriteAllText((Join-Path $dir $files[$game]),$fixtures[$game])}
    }
    [IO.File]::WriteAllText("$root\Minecraft\launcher.bat",'java -Xmx2G -jar server.jar nogui')
    [IO.File]::WriteAllText("$root\ProjectZomboid\StartServer64.bat",'".\jre64\bin\java.exe" -Xms1G -Xmx2G zombie.network.GameServer %1 %2')
    [IO.File]::WriteAllText("$root\Valheim\launcher.bat",'valheim_server.exe -password "FIXTURE_PRIVATE"')
    [IO.File]::WriteAllText("$root\Palworld\launcher.bat",'FactoryServer.exe -port=1234')
    [IO.File]::WriteAllText("$root\SPT\launcher.bat",'echo FIXTURE_PRIVATE > untrusted.txt')
    $rows=@(Get-Comparison $root)
    if($rows.Count -ne 8 -or ($rows | ConvertTo-Json) -match 'FIXTURE_PRIVATE' -or
        ($rows.ConfigCheck -join ',') -cne 'PortMatches,PortDiffers,ParsedOnly,PortMatches,PortMatches,ParsedOnly,ParsedOnly,LauncherOnly' -or
        ($rows.BatchCheck -join ',') -cne 'SupportedTarget,SupportedTarget,Missing,Missing,ReviewTarget,Missing,Review,SupportedTarget' -or
        @(Get-ChildItem -LiteralPath $root -Recurse -File -Force).Count -ne 12){throw 'Offline sample check failed.'}
    'PASS offline sample fixtures, adapter checks, mismatches, missing files, redaction and no extra files'
}finally{
    if([IO.Directory]::Exists($root) -and (Split-Path (LocalPath $root)) -eq (Join-Path $base Backups) -and (Split-Path $root -Leaf) -match '^defaults-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}
