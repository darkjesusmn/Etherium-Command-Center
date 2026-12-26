#requires -Version 7.4
[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [ValidateSet('Stable','Beta','Auto')][string]$Channel='Auto',
    [switch]$Sign,
    [string]$SdkArchive
)
$ErrorActionPreference='Stop'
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
$private=$public=$null
try {
    if ($Sign) {
        $private=[Security.Cryptography.RSA]::Create()
        $public=[Security.Cryptography.RSA]::Create()
        try {
            $private.ImportFromPem($env:ECC_UPDATE_SIGNING_KEY_PEM)
        } catch { throw 'Missing or invalid update signing key.' }
        finally { Remove-Item Env:ECC_UPDATE_SIGNING_KEY_PEM -ErrorAction SilentlyContinue }
        $pin=Get-Content "$root/Desktop/Host/Ecc.UpdatePublicKey.pem" -Raw
        if ($pin.Contains('PRIVATE KEY') -or $pin -notmatch '^-----BEGIN PUBLIC KEY-----') { throw 'Expected a public SPKI pin.' }
        $public.ImportFromPem($pin)
        if ($public.KeySize -lt 2048 -or $private.ExportSubjectPublicKeyInfoPem() -cne $public.ExportSubjectPublicKeyInfoPem()) {
            throw 'Signing key does not match an approved publisher key.'
        }
    }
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
    if ($Sign) {
        $hash=[Security.Cryptography.HashAlgorithmName]::SHA256
        $padding=[Security.Cryptography.RSASignaturePadding]::Pkcs1
        $signature=$private.SignData($bytes,$hash,$padding)
        if (!$public.VerifyData($bytes,$signature,$hash,$padding)) { throw 'Signature verification failed.' }
        [IO.File]::WriteAllBytes("$out/$name.json.sig",$signature)
    }
    if ($Sign) { & "$PSScriptRoot/Test-EccUpdatePackage.ps1" -Zip $zip -Version $version -Channel $Channel }
    $revision=if ($env:GITHUB_SHA -cmatch "^[a-f0-9]{40}$") {$env:GITHUB_SHA} else {"local"}
    [ordered]@{revision=$revision;version=$version;sha256=$manifest.sha256;signed=[bool]$Sign;files=@($paths.Keys)} |
        ConvertTo-Json | Set-Content "$out/ECC-build-receipt.json"
    Write-Host "[CONTEXT] Built $name ($Channel), signed=$Sign, files=$($paths.Count), SHA256=$($manifest.sha256) in $out"
} catch {
    Write-Warning "[ERROR] Candidate build failed. Do not distribute this output."
    throw
} finally {
    Write-Host "[PERF] Candidate build elapsed $($clock.ElapsedMilliseconds) ms"
    if ($private) { $private.Dispose() }
    if ($public) { $public.Dispose() }
}
