#requires -Version 7.4
[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [ValidateSet('Stable','Beta','Auto')][string]$Channel='Auto',
    [string]$SdkArchive
)
$ErrorActionPreference='Stop'
if (Test-Path -LiteralPath Env:ECC_UPDATE_SIGNING_KEY_PEM) { throw 'Unsigned build requires a clean environment without a signing key.' }
$root=Split-Path $PSScriptRoot
$build=Join-Path $root ('Desktop/Host/obj/update-'+[guid]::NewGuid().ToString('N'))
if (!$OutputDirectory) { $OutputDirectory="$root/Desktop/Host/obj/updates" }
$out=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if ($root.StartsWith('\\') -or $out.StartsWith('\\')) { throw 'Use local source and output directories.' }
if ((Test-Path -LiteralPath $out) -and (Get-ChildItem -LiteralPath $out -Force)) { throw 'Use an empty output directory.' }

$version=([xml](Get-Content "$root/Desktop/Ecc.Version.props" -Raw)).Project.PropertyGroup.Version
if($Channel -eq 'Auto'){ $Channel=if($version.Contains('-')){'Beta'}else{'Stable'} }
$Channel=if ($Channel -eq 'Beta') {'Beta'} else {'Stable'}
if ($version.Length -gt 64 -or $version -cnotmatch '^(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?$' -or
    (($Channel -eq 'Beta') -ne $version.Contains('-'))) { throw 'Expected a numeric Stable version or a -beta.N Beta version.' }
$name="ECC-$version-win-x64"
$clock=[Diagnostics.Stopwatch]::StartNew()
Write-Verbose "[DEBUG] Building $Channel candidate for $version."
try {
    & "$PSScriptRoot/Test-EccSourceCheckout.ps1" -HostOutputDirectory $build -SdkArchive $SdkArchive
    $list="$root/Source.txt"
    if (!(Test-Path $list)) { $list="$root/Docs/Phase1-Git/Source.txt" }
    $paths=[ordered]@{}
    foreach ($path in Get-Content -LiteralPath $list) {
        if ($path -cmatch '^(Desktop/(?!Test-)[\w.-]+\.ps1|Desktop/Web/[\w.-]+\.(js|css|html|svg)|Modules/[\w.-]+\.(ps1|psm1|cs))$') {
            $paths.Add($path,"$root/$path")
        }
    }
    foreach ($required in 'Desktop/Start-Preview.ps1','Desktop/Web/settings.js','Modules/ServerManager.psm1') {
        if (!$paths.Contains($required)) { throw "Missing source input $required" }
    }
    foreach ($file in 'Ecc.Desktop.dll','Ecc.ProfileTypes.dll','Ecc.Desktop.deps.json','Ecc.Desktop.runtimeconfig.json',
        'Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll','WebView2Loader.dll') {
        $paths.Add("Desktop/Host/bin/Portable/$file","$build/$file")
    }
    $inventory=Get-Content "$root/Desktop/Host/Ecc.UpdateFiles.txt"
    if (Compare-Object $inventory @($paths.Keys) -CaseSensitive) {throw "Package differs from trusted update inventory."}
    [void][IO.Directory]::CreateDirectory($out)
    $zip="$out/$name.zip"
    $archive=[IO.Compression.ZipFile]::Open($zip,'Create')
    try {
        foreach ($entry in $paths.GetEnumerator()) {
            $item=$archive.CreateEntry($entry.Key)
            $item.LastWriteTime=[DateTimeOffset]::UnixEpoch.AddYears(30)
            $source=[IO.File]::OpenRead($entry.Value)
            try {
                $target=$item.Open()
                try { $source.CopyTo($target) } finally { $target.Dispose() }
            } finally { $source.Dispose() }
        }
    } finally { $archive.Dispose() }
    $manifest=[ordered]@{
        schema=1; dataSchema=1; version=$version; channel=$Channel; architecture='win-x64'; minUpdater=1
        file="$name.zip"; length=(Get-Item -LiteralPath $zip).Length
        sha256=(Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $bytes=[Text.Encoding]::UTF8.GetBytes(($manifest | ConvertTo-Json -Compress))
    [IO.File]::WriteAllBytes("$out/$name.json",$bytes)
    $revision=if ($env:GITHUB_SHA -cmatch "^[a-f0-9]{40}$") {$env:GITHUB_SHA} else {"local"}
    [ordered]@{revision=$revision;version=$version;sha256=$manifest.sha256;signed=$false;files=@($paths.Keys)} |
        ConvertTo-Json | Set-Content "$out/ECC-build-receipt.json"
    Write-Host "[CONTEXT] Built $name ($Channel), signed=false, files=$($paths.Count), SHA256=$($manifest.sha256) in $out"
} catch {
    Write-Warning "[ERROR] Candidate build failed. Do not distribute this output."
    throw
} finally {
    Write-Host "[PERF] Candidate build elapsed $($clock.ElapsedMilliseconds) ms"
}
