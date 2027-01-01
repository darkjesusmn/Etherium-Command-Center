# Disposable local host with synthetic navigation and native recording. No profiles, server
# worker, bot, update feed or HTTP listener. Use ECC's pinned WebView2 runtime.
param([switch]$Resize,[switch]$TraceFrames,[switch]$CompareRecording)
if($Resize -and $TraceFrames){throw 'TraceFrames records navigation only.'}
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host/obj/phase14-native-"+[guid]::NewGuid().ToString('N'))
$dir="$test/Desktop/Host"
New-Item -ItemType Directory -Path $dir,"$test/Fixture","$test/Modules" | Out-Null
Copy-Item "$PSScriptRoot/Host/*.cs","$PSScriptRoot/Host/Ecc.Desktop.csproj","$PSScriptRoot/Host/Ecc.UpdateFiles.txt","$PSScriptRoot/Test-Phase14Native.cs" $dir
Copy-Item "$PSScriptRoot/Ecc.Version.props" "$test/Desktop"
# Build the same resource set as the portable host, without starting any updater.
New-Item -ItemType Directory -Path "$test/Tools","$test/Desktop/Web" | Out-Null
Copy-Item "$PSScriptRoot/Host/Ecc.UpdatePublicKey.pem" $dir
Copy-Item "$PSScriptRoot/Web/lan-users.*" "$test/Desktop/Web"
foreach($part in 'Worker','Backup','Transaction','Window'){
    Copy-Item -LiteralPath "$root/Tools/EccUpdate$part.ps1" -Destination "$test/Tools"
}
Copy-Item "$PSScriptRoot/Web/*" "$test/Fixture" -Recurse
Copy-Item "$root/Modules/PerformanceCounterReader.cs","$root/Modules/BoundedLogReader.cs" "$test/Modules"
$manifest=Get-Content "$root/Requirements/Windows-x64.json" -Raw | ConvertFrom-Json
$runtime=@($manifest.Groups.Folder | Where-Object { $_ -match '^WebView2/Runtime/[0-9.]+$' })
if($runtime.Count -ne 1){throw 'Expected one portable WebView2 runtime'}
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$dir/Ecc.Desktop.csproj" "-p:WebViewSdk=$root/Requirements/WebView2/SDK/1.0.4402.50" -p:StartupObject=Ecc.Desktop.ServerChannel -p:OutputType=Exe -c Release -clp:ErrorsOnly
    if($LASTEXITCODE){throw 'Native recording probe build failed'}
    $mode=if($Resize){'resize'}else{'navigation'}
    dotnet "$dir/bin/Release/net10.0-windows/Ecc.Desktop.dll" "$test/Fixture" (Join-Path "$root/Requirements" $runtime[0]) $mode "$TraceFrames"

    if($LASTEXITCODE){throw 'Native recording probe failed'}
    if($TraceFrames){Write-Output "$test/Fixture/frame-costs.json"}
    if($CompareRecording){
        $second="$test/NoRecording"
        Copy-Item "$PSScriptRoot/Web" $second -Recurse
        dotnet "$dir/bin/Release/net10.0-windows/Ecc.Desktop.dll" $second (Join-Path "$root/Requirements" $runtime[0]) $mode "$TraceFrames" rec-off
        if($LASTEXITCODE){throw 'Native recording-off probe failed'}
    }
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
}

