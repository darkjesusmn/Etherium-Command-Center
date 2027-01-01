# Disposable local host with synthetic performance samples. No profiles, server
# worker, bot, update feed or HTTP listener. Use ECC's pinned WebView2 runtime.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host/obj/phase12-native-"+[guid]::NewGuid().ToString('N'))
$dir="$test/Desktop/Host"
New-Item -ItemType Directory -Path $dir,"$test/Fixture","$test/Modules" | Out-Null
Copy-Item "$PSScriptRoot/Host/*.cs","$PSScriptRoot/Host/Ecc.Desktop.csproj","$PSScriptRoot/Host/Ecc.UpdateFiles.txt","$PSScriptRoot/Test-Phase12Native.cs" $dir
Copy-Item "$PSScriptRoot/Ecc.Version.props" "$test/Desktop"
Copy-Item "$PSScriptRoot/Web/history.js","$PSScriptRoot/Web/planning.css","$PSScriptRoot/Web/desktop.css" "$test/Fixture"
Copy-Item "$root/Modules/PerformanceCounterReader.cs","$root/Modules/BoundedLogReader.cs" "$test/Modules"
$manifest=Get-Content "$root/Requirements/Windows-x64.json" -Raw | ConvertFrom-Json
$runtime=@($manifest.Groups.Folder | Where-Object { $_ -match '^WebView2/Runtime/[0-9.]+$' })
if($runtime.Count -ne 1){throw 'Expected one portable WebView2 runtime'}
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$dir/Ecc.Desktop.csproj" "-p:WebViewSdk=$root/Requirements/WebView2/SDK/1.0.4402.50" -p:StartupObject=Ecc.Desktop.ServerChannel -p:OutputType=Exe -clp:ErrorsOnly
    if($LASTEXITCODE){throw 'Native planning probe build failed'}
    dotnet "$dir/bin/Debug/net10.0-windows/Ecc.Desktop.dll" "$test/Fixture" (Join-Path "$root/Requirements" $runtime[0])
    if($LASTEXITCODE){throw 'Native planning probe failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
}
