# Disposable local host with synthetic scoped agent observations. No profiles, server
# worker, bot, update feed or HTTP listener. Use ECC's pinned WebView2 runtime.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host/obj/phase13-native-"+[guid]::NewGuid().ToString('N'))
$dir="$test/Desktop/Host"
New-Item -ItemType Directory -Path $dir,"$test/Fixture","$test/Modules","$test/Tools" | Out-Null
# Use the normal host project with its four embedded resources. This test
# never launches the updater or installs a package.
foreach($part in 'Worker','Backup','Transaction','Window'){
    Copy-Item -LiteralPath "$root/Tools/EccUpdate$part.ps1" -Destination "$test/Tools"
}
Copy-Item "$PSScriptRoot/Host/*.cs","$PSScriptRoot/Host/Ecc.Desktop.csproj","$PSScriptRoot/Host/Ecc.UpdateFiles.txt","$PSScriptRoot/Test-Phase13Native.cs" $dir
Copy-Item "$PSScriptRoot/Ecc.Version.props" "$test/Desktop"
Copy-Item "$PSScriptRoot/Web/agent-tools.js","$PSScriptRoot/Web/agent-tools.css","$PSScriptRoot/Web/agents.css","$PSScriptRoot/Web/desktop.css" "$test/Fixture"
Copy-Item "$root/Modules/PerformanceCounterReader.cs","$root/Modules/BoundedLogReader.cs" "$test/Modules"
$manifest=Get-Content "$root/Requirements/Windows-x64.json" -Raw | ConvertFrom-Json
$runtime=@($manifest.Groups.Folder | Where-Object { $_ -match '^WebView2/Runtime/[0-9.]+$' })
if($runtime.Count -ne 1){throw 'Expected one portable WebView2 runtime'}
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$dir/Ecc.Desktop.csproj" "-p:WebViewSdk=$root/Requirements/WebView2/SDK/1.0.4402.50" -p:StartupObject=Ecc.Desktop.ServerChannel -p:OutputType=Exe -clp:ErrorsOnly
    if($LASTEXITCODE){throw 'Native agent tools probe build failed'}
    dotnet "$dir/bin/Debug/net10.0-windows/Ecc.Desktop.dll" "$test/Fixture" (Join-Path "$root/Requirements" $runtime[0])
    if($LASTEXITCODE){throw 'Native agent tools probe failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
}

