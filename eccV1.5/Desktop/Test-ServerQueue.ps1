param([switch]$Maintenance,[switch]$Hytale,[switch]$Transport)
$ErrorActionPreference='Stop'
if(($Maintenance -and $Hytale) -or ($Transport -and ($Maintenance -or $Hytale))){throw 'Choose one fixture.'}
$root=Split-Path $PSScriptRoot
if($root.StartsWith('\\')){throw 'Run the queue fixture from a local development copy.'}
if($Transport){
    $pins=[ordered]@{}
    foreach($inputFile in 'Test-ServerQueue.ps1','Test-ServerQueue.cs','Test-PhaseATransport.cs','Test-PhaseAPeer.ps1','Host/ServerChannel.cs','Host/DesktopTrace.cs'){
        $pins["Desktop/$inputFile"]=(Get-FileHash -LiteralPath "$PSScriptRoot/$inputFile").Hash
    }
}
$test=Join-Path $PSScriptRoot ("Host\obj\queue-"+[guid]::NewGuid().ToString("N"))
$hostPath=Join-Path $test 'Desktop\Host'
$fixture=Join-Path $test 'Fixture'
New-Item -ItemType Directory -Path $hostPath,"$fixture\Profiles","$test\Modules" | Out-Null
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Test-ServerQueue.cs" $hostPath
Copy-Item "$PSScriptRoot\Host\Ecc.UpdateFiles.txt" $hostPath
# Mirror host resources in isolation without invoking the updater or opening a listener.
New-Item -ItemType Directory -Path "$test\Tools","$test\Desktop\Web" | Out-Null
Copy-Item "$PSScriptRoot\Host\Ecc.UpdatePublicKey.pem" $hostPath
Copy-Item "$PSScriptRoot\Web\lan-users.*" "$test\Desktop\Web"
Copy-Item "$root\Tools\EccUpdateWorker.ps1","$root\Tools\EccUpdateBackup.ps1","$root\Tools\EccUpdateTransaction.ps1","$root\Tools\EccUpdateWindow.ps1" "$test\Tools"
Copy-Item "$PSScriptRoot/Test-Phase12Cycle.cs" $hostPath
Copy-Item "$PSScriptRoot/Test-PhaseATransport.cs" $hostPath
Copy-Item "$PSScriptRoot\Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs" "$test\Modules"
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.ServerChannel -p:OutputType=Exe --verbosity quiet
    if($LASTEXITCODE){throw 'Queue test build failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
if($Transport){
    # The real channel launches this disposable peer instead of a game worker.
    # It cannot read profiles or execute commands. Only action names leave it.
    New-Item -ItemType Directory -Path "$test/Peer/Desktop"|Out-Null
    Copy-Item "$PSScriptRoot/Test-PhaseAPeer.ps1" "$test/Peer/Desktop/ServerBridge.ps1"
    dotnet "$hostPath/bin/Debug/net10.0-windows/Ecc.Desktop.dll" "$test/Peer" $fixture transport
    if($LASTEXITCODE){throw "Transport test failed. Fixture retained at $test"}
    foreach($path in $pins.Keys){
        if((Get-FileHash -LiteralPath "$root/$path").Hash -ne $pins[$path]){throw "Transport source changed $path"}
    }
    $receipt=Get-Content "$fixture/Transport.json" -Raw|ConvertFrom-Json -AsHashtable
    $receipt.Hashes=$pins
    $receipt.Harness=$pins['Desktop/Test-ServerQueue.ps1']
    $receipt.Scope='Native server channel and desktop journal with inert PowerShell peer. No game processes or network listeners.'
    $receipt|ConvertTo-Json -Depth 6|Set-Content "$root/Docs/PhaseA-Evidence/Transport.json" -Encoding utf8NoBOM
    return
}
$game=New-Item -ItemType Directory -Path "$fixture/SyntheticGame"
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$($game.FullName)\EccFixture.exe" (Join-Path $root 'Tools\ServerControlFixture.cs')
if($LASTEXITCODE){throw 'Synthetic server compile failed'}
$draft=@{id='custom';prefix='FIX';profile='Console Fixture';directory=$game.FullName;executable='EccFixture.exe';args='fixture-argument'
    launch='Manual';priority='Normal';config='';protocol='Console';address='127.0.0.1';remote='';ram=''
    capacity=10;port=2456;save=5;restart=360;warning=5;poll=5;cpu=90;memory=90;retries=3
    auto=$false;boot=$false;backup=$false;drain=$false;monitor=$false;readback=$false;waiting=$false}
$created=$draft|ConvertTo-Json -Compress|powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/ProfileBridge.ps1" -Root $fixture -Action Create|ConvertFrom-Json
if(!$created.ok){throw "Synthetic profile failed: $($created.error)"}
$path="$fixture/Profiles/Console_Fixture.json"
$p=Get-Content $path -Raw|ConvertFrom-Json -AsHashtable
if($p.FolderPath -ne $game.FullName -or $p.Executable -ne 'EccFixture.exe'){throw 'Unexpected fixture target'}
$p.HideConsoleWindow=$true
$p.StopMethod='stdin'
$p.SaveMethod='stdin'
$p.StdinStopCommand='stop'
$p.StdinSaveCommand='save'
$p.SaveWaitSeconds=2
if($Hytale){
    Copy-Item "$game/EccFixture.exe" "$game/java.exe"
    Set-Content "$game/HytaleServer.jar" 'Synthetic fixture'
    $p.DesktopJavaPath="$game\java.exe"
    $p.Executable='HytaleServer.jar'
    $p.KnownGame='Hytale'
    $p.StopMethod='processKill'
    $p.StdinPreferWindow=$true
    $p.StdinStopCommand=''
    $p.SaveMethod='none'
    $p.StdinSaveCommand=''
}
if($Maintenance){
    # Exercise the production game identity check with a recognized image name.
    Copy-Item "$game/EccFixture.exe" "$game/minecraft_server.exe"
    $p.Executable='minecraft_server.exe'
    $p.KnownGame='Minecraft'
    $p.StdinPreferWindow=$false
    $p.StdinSaveCommand='save-all'
    $p.ServerLogRoot=(New-Item -ItemType Directory -Path "$game/logs").FullName
    $p.ServerLogFile='latest.log'
    $p.ServerLogPath="$game/logs/latest.log"
    Set-Content -LiteralPath $p.ServerLogPath -Value 'Old session'
    Set-Content -LiteralPath "$game/maintenance.fixture" -Value 'readiness'
}
$p|ConvertTo-Json -Depth 32|Set-Content $path -Encoding utf8NoBOM
Set-Content "$game/backup.fixture" 'delay'
try{
    dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $root $fixture
}finally{
    Set-Content -LiteralPath "$game/exit.fixture" -Value 'done'
}
if($LASTEXITCODE){throw "Queue test failed. Fixture retained at $test"}
