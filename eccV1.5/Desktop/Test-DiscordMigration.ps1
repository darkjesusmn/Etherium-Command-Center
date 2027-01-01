$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host\obj\discord-"+[guid]::NewGuid().ToString("N"))
$hostPath=Join-Path $test 'Desktop\Host'
$fixture=Join-Path $test 'Fixture'
New-Item -ItemType Directory -Path $hostPath,"$fixture\Profiles","$test\Modules" | Out-Null
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Test-DiscordMigration.cs" $hostPath
Copy-Item "$PSScriptRoot\Host\Ecc.UpdateFiles.txt" $hostPath
Copy-Item "$PSScriptRoot\Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs" "$test\Modules"
# Run the real worker and Classic formatter with a transport that cannot reach Discord.
New-Item -ItemType Directory -Path "$fixture/Desktop","$fixture/Modules" | Out-Null
Copy-Item "$PSScriptRoot/DiscordBridge.ps1","$PSScriptRoot/DiscordRules.ps1","$PSScriptRoot/WorkerTiming.ps1" "$fixture/Desktop"
Copy-Item "$root/Modules/*.psm1","$root/Modules/*.cs" "$fixture/Modules" -Exclude 'DiscordListener.psm1'
$listener=Get-Content "$root/Modules/DiscordListener.psm1" -Raw
$first=$listener.IndexOf('function _DiscordRequest {')
$last=$listener.IndexOf('function _SendBotMessage {')
if($first -lt 0 -or $last -le $first){throw 'Missing fixture boundaries'}
Set-Content "$fixture/Modules/DiscordListener.psm1" ($listener.Substring(0,$first)+(Get-Content "$root/Tools/DiscordFixture.ps1" -Raw)+"`n"+$listener.Substring($last)) -Encoding utf8BOM
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.DiscordChannel -p:OutputType=Exe --verbosity quiet
    if($LASTEXITCODE){throw 'Discord test build failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $fixture
if($LASTEXITCODE){throw "Discord migration test failed. Fixture retained at $test"}
