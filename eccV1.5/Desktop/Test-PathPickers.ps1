$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$base=Join-Path $PSScriptRoot ('Host\obj\pickers-'+[guid]::NewGuid().ToString('N'))
$hostPath=Join-Path $base 'Desktop\Host'
$fixture=Join-Path $base 'Fixture'
New-Item -ItemType Directory -Path $hostPath,"$base\Modules","$fixture\Client Folder","$fixture\Server","$fixture\Denied" | Out-Null
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Test-PathPickers.cs" $hostPath
Copy-Item "$PSScriptRoot\Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs" "$base\Modules"
Copy-Item "$PSScriptRoot\Web\images.js" $fixture
$wizard=Get-Content "$PSScriptRoot\Web\wizard.js" -Raw
$request=$wizard.Substring($wizard.IndexOf(' let nextRequest='),$wizard.IndexOf(' if(nativeProfiles){')-$wizard.IndexOf(' let nextRequest='))
$handlers=$wizard.Substring($wizard.IndexOf('   window.browseProfileFolder='),$wizard.IndexOf('   window.chrome.webview.addEventListener')-$wizard.IndexOf('   window.browseProfileFolder='))
Set-Content -Path "$fixture\index.html" -Encoding UTF8 -Value @"
<!doctype html><body><button id="choose"></button><input id="draft"><script src="images.js"></script><script>
$request
$handlers
const panel=gameImages.settingsPanel({prefix:'Fixture',id:'pz',setup:{revision:'fixture'}})
document.body.append(panel)
const source=panel.querySelector('input'),browse=panel.querySelectorAll('button')[1]
let failure='',reply
window.chrome.webview.addEventListener('message',e=>reply=e.data)
</script></body>
"@
Set-Content -Path "$fixture\Server\game.ini" -Value '[test]'
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$runtime=Get-ChildItem "$root\Requirements\WebView2\Runtime" -Directory | Select-Object -First 1
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.PickerTests -p:OutputType=Exe --verbosity quiet -clp:ErrorsOnly
    if($LASTEXITCODE){throw 'Picker test build failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $runtime.FullName $fixture
if($LASTEXITCODE){throw "Picker test exited $LASTEXITCODE. Fixture retained at $base"}
$journal=Get-Content "$fixture\Logs\Desktop\*" | Where-Object { $_ -like '*Profile path picker*' }
foreach($level in 'DEBUG','CONTEXT','PERF','ERROR'){
    if(!($journal | Select-String -SimpleMatch "[$level]")){throw "Missing $level picker evidence"}
}
if($journal | Select-String -SimpleMatch $fixture){throw 'Fixture path entered journal'}
'PASS Picker journal includes DEBUG, CONTEXT, PERF and ERROR without fixture paths.'
