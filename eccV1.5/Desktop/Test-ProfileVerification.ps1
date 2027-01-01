# Inert game trees only. No game processes, saved user profiles or network probes.
$ErrorActionPreference='Stop'
Push-Location (Split-Path $PSScriptRoot)
$previous=@{}
$previousWork=[AppDomain]::CurrentDomain.GetData('Ecc.WorkerTiming')
$previousModule=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
$root=Join-Path $PWD ('Desktop\Host\obj\verify-eight-'+[guid]::NewGuid().ToString('N'))
try {
    $dll=Join-Path $PWD 'Desktop/Host/bin/Portable/Ecc.ProfileTypes.dll'
    if([IO.File]::Exists($dll)){[void][Reflection.Assembly]::LoadFrom($dll)}
    Import-Module ./Modules/ProfileManager.psm1 -DisableNameChecking
    if(!('Ecc.ConfigFiles' -as [type])){Add-Type -Path ./Modules/ConfigFiles.cs}
    . ./Desktop/LocalGuards.ps1
    . ./Desktop/ProfileVerification.ps1
    function Fail($message){throw $message}
    $limits=@{port=65535;save=2147483647;restart=2147483647}
    [void][IO.Directory]::CreateDirectory($root)
    foreach($variable in 'USERPROFILE','LOCALAPPDATA','APPDATA','ProgramFiles','ProgramFiles(x86)','JAVA_HOME','PATH'){
        $previous[$variable]=[Environment]::GetEnvironmentVariable($variable)
        [Environment]::SetEnvironmentVariable($variable,$root)
    }
    function New-Fixture($id,$game,$exe,$protocol='Console',$port=0){
        $folder=Join-Path $root $id
        $script:profile=@{KnownGame=$game;FolderPath=$folder;Executable=$exe;StopMethod='stdin';SaveMethod='stdin';EccDesktop=@{protocol=$protocol}}
        $script:row=@{id=$id;protocol=$protocol;remote=$port;launch='Original';executable=$exe;directory=$folder}
        if($port){$script:profile[$protocol+'Port']=$port}
        Write-Fixture $exe 'inert test file'
    }
    function Write-Fixture($relative,$contents){
        $path=Join-Path $profile.FolderPath $relative
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
        [IO.File]::WriteAllText($path,$contents)
    }
    function Get-FixtureState {
        $tree=foreach($path in [IO.Directory]::EnumerateFileSystemEntries($root,'*','AllDirectories')){
            $path
            if([IO.File]::Exists($path)){
                [IO.File]::GetLastWriteTimeUtc($path).Ticks
                [Convert]::ToBase64String([IO.File]::ReadAllBytes($path))
            }
        }
        @($profile,$row,$tree)|ConvertTo-Json -Depth 16 -Compress
    }
    function Test-Fixture($severity,$action,$mode='offline',$discovered='',$reason=''){
        $before=Get-FixtureState
        $result=Invoke-DesktopVerification $profile $row $mode
        if($reason -and $reason -notin $result.findings.reason){throw "Expected $reason, got $($result.findings.reason)"}
        if($before -cne (Get-FixtureState)){throw "$($row.id) mutated profile or files"}
        $json=$result|ConvertTo-Json -Depth 16 -Compress
        if($json -match 'fixture-private'){throw "$($row.id) leaked a secret"}
        if(!$result.status -or !$result.message -or !$result.severity){throw "$($row.id) missing summary"}
        $found=$false
        foreach($item in $result.findings){
            if(!$item.message -or $item.severity -notin 'blocked','optional','pending','mismatch','untested','ready'){throw "$($row.id) invalid finding"}
            if($item.action -notin 'launcher','credentials','files','connections','verify','java','config','logs','import'){throw "$($row.id) unknown repair action $($item.action)"}
            if($item.severity -eq $severity -and (!$action -or $item.action -eq $action)){$found=$true}
        }
        if($discovered -and !$result.discovery[$discovered]){throw "$($row.id) discovery missing $discovered"}
        if(!$found -or ($severity -ne 'blocked' -and $result.severity -eq 'blocked')){
            throw "$($row.id) expected $severity $action, got $json"
        }
        Write-Output "PASS $($row.id) $mode $severity $action"
    }

    . ./Desktop/WorkerTiming.ps1
    . ./Desktop/ProfileDiscovery.ps1
    $env:PATH="$root\bad*entry;$root\missing;$root"
    [IO.File]::WriteAllText("$root\java.exe",'inert')
    foreach($game in 'Minecraft','Hytale'){
        $resources=Find-DesktopProfileResources @{KnownGame=$game;FolderPath=$root}
        if(!$resources.javaOnPath -or $resources.java -ne "$root\java.exe" -or $script:eccWork.LocalPath.errors){throw "$game optional Java discovery"}
    }
    try{LocalPath "$root\bad*entry";throw 'Invalid saved path accepted'}catch [IO.InvalidDataException]{}
    if($script:eccWork.LocalPath.errors -ne 1){throw 'Saved path failure was not recorded'}
    $env:PATH=$root
    [IO.File]::Delete("$root\java.exe")
    New-Fixture mc Minecraft run.bat RCON 25575
    Write-Fixture server.properties "enable-rcon=false`nrcon.password=`nrcon.port=25575"
    Test-Fixture optional credentials offline config
    $profile.RconHost='192.0.2.1'
    Test-Fixture blocked connections settings
    Test-Fixture mismatch connections connection
    $profile.RconHost='127.0.0.1'
    $profile.Executable=$row.executable='missing.bat'
    Test-Fixture blocked launcher offline executable

    New-Fixture dz 7DaysToDie 7DaysToDieServer.exe Telnet 8081
    Write-Fixture serverconfig.xml '<ServerSettings><property name="TelnetPassword" value=""/><property name="TelnetPort" value="8081"/><property name="TelnetEnabled" value="false"/></ServerSettings>'
    Test-Fixture optional credentials
    Write-Fixture serverconfig.xml '<ServerSettings><property></ServerSettings>'
    Test-Fixture mismatch config files

    New-Fixture pw Palworld PalServer.exe RCON 25575
    $profile.RconPassword='fixture-private-old'
    Write-Fixture 'Pal\Saved\Config\WindowsServer\PalWorldSettings.ini' 'OptionSettings=(AdminPassword="fixture-private-new",RCONPort=25575,RCONEnabled=True)'
    Test-Fixture mismatch import
    $profile.RestPollOnlyWhenRunning=$false
    Test-Fixture blocked connections
    $profile.RestPollOnlyWhenRunning=$true
    $profile.RestProtocol='ftp'
    Test-Fixture blocked connections

    New-Fixture pz ProjectZomboid StartServer64.bat RCON 27015
    Write-Fixture StartServer64.bat '".\jre64\bin\java.exe" -Xms1G -Xmx2G zombie.network.GameServer %1 %2'
    $profile.ConfigRoot=$profile.FolderPath
    $profile.LaunchArgs='-servername TestWorld'
    Test-Fixture pending
    Write-Fixture TestWorld.ini "RCONPassword=`nRCONPort=27015"
    Test-Fixture optional credentials
    Write-Fixture TestWorld.ini "RCONPassword=fixture-private-pz`nRCONPort=27015"
    $profile.RconPassword='fixture-private-pz'
    Test-Fixture ready

    New-Fixture hy Hytale HytaleServer.jar
    Write-Fixture Assets.zip 'inert assets'
    Test-Fixture blocked java -reason profile_java_auto_missing
    Write-Fixture 'jre\bin\java.exe' 'inert java'
    Test-Fixture blocked java offline java profile_java_review_missing
    try{Assert-EccLaunchJava ($profile.Clone());throw 'Automatically trusted bundled Java'}catch [IO.InvalidDataException]{}
    $profile.DesktopJavaPath=Join-Path $profile.FolderPath 'jre\bin\java.exe'
    Test-Fixture ready
    $profile.Remove('DesktopJavaPath')
    $env:JAVA_HOME=Join-Path $profile.FolderPath 'jre'
    $env:PATH='.;relative'
    Test-Fixture ready
    $copy=$profile.Clone()
    Assert-EccLaunchJava $copy
    if($copy.DesktopJavaPath -ne "$env:JAVA_HOME\bin\java.exe"){throw 'JAVA_HOME was not pinned'}
    $profile.DesktopJavaPath=Join-Path $root 'missing\java.exe'
    Test-Fixture blocked java -reason profile_java_missing
    try{Assert-EccLaunchJava ($profile.Clone());throw 'Ignored broken override'}catch [IO.InvalidDataException]{}
    $profile.Remove('DesktopJavaPath')
    Write-Fixture 'other\bin\java.exe' 'inert path'
    $env:PATH=Join-Path $profile.FolderPath 'other\bin'
    $copy=$profile.Clone()
    $copy.Executable='java'
    $copy.LaunchArgs='-jar HytaleServer.jar'
    Assert-EccLaunchJava $copy
    if($copy.DesktopJavaPath -ne "$env:PATH\java.exe"){throw 'PATH did not win'}
    $env:JAVA_HOME=$root
    $env:PATH=Join-Path $profile.FolderPath 'jre\bin'
    Test-Fixture ready
    $env:PATH=$root

    New-Fixture sf Satisfactory FactoryServer.exe
    $profile.ConfigRoot='Saved\Config\WindowsServer'
    Test-Fixture pending
    $profile.SatisfactoryApiPort=$row.remote=7777
    $row.protocol='HTTPS API'
    $profile.StopMethod='SatisfactoryApi'
    Test-Fixture mismatch credentials settings

    New-Fixture vh Valheim valheim_server.exe
    $profile.ServerLogPath='server.log'
    Test-Fixture pending logs
    Write-Fixture valheim_server.log 'fixture-private-log'
    Test-Fixture mismatch logs offline ServerLogPath

    New-Fixture spt SPT SPT.Server.exe
    Test-Fixture ready
    Test-Fixture untested connections connection
    $row.auto=$true
    $row.warning=0
    foreach($interval in '1','100000','2147483647','0','2147483648','9999999999','1.5',''){
        $row.save=$row.restart=$interval
        $result=Invoke-DesktopVerification $profile $row settings
        $issues=@($result.findings|Where-Object action -eq automation)
        $expected=if($interval -in '1','100000','2147483647'){0}else{2}
        if($issues.Count -ne $expected){throw "Unexpected interval findings for '$interval': $($issues.message)"}
    }
    Write-Output 'PASS save and restart verification at and beyond whole minute limits'
} finally {
    [AppDomain]::CurrentDomain.SetData('Ecc.WorkerTiming',$previousWork)
    [AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',$previousModule)
    foreach($variable in $previous.Keys){[Environment]::SetEnvironmentVariable($variable,$previous[$variable])}
    if([IO.Directory]::Exists($root) -and (Split-Path $root) -eq (Join-Path $PWD Desktop\Host\obj) -and (Split-Path $root -Leaf) -match '^verify-eight-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $root -Recurse -Force
    }
    Pop-Location
}
