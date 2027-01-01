$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host\obj\ai-metrics-"+[guid]::NewGuid().ToString("N"))
$hostPath=Join-Path $test 'Desktop\Host'
$fixture=Join-Path $test 'Fixture'
New-Item -ItemType Directory -Path $hostPath,"$fixture\Profiles","$test\Modules" | Out-Null
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Test-AiMetrics.cs" $hostPath
Copy-Item "$PSScriptRoot\Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs" "$test\Modules"
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.DesktopWindow -p:OutputType=Exe --verbosity quiet
    if($LASTEXITCODE){throw 'AI metrics test build failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $fixture
if($LASTEXITCODE){throw "AI metrics test failed. Fixture retained at $test"}
