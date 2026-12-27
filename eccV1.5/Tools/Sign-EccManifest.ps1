#requires -Version 7.4
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Directory,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][ValidateSet('Stable','Beta')][string]$Channel,
    [Parameter(Mandatory)][string]$Revision
)
$ErrorActionPreference='Stop'
$clock=[Diagnostics.Stopwatch]::StartNew()
$private=$public=$null
try {
    Write-Verbose '[DEBUG] Checking unsigned candidate against the reviewed revision and package.'
    if ($Revision -cnotmatch '^[a-f0-9]{40}\z' -or $Version.Length -gt 64 -or
        $Version -cnotmatch '^(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z' -or
        (($Channel -eq 'Beta') -ne $Version.Contains('-'))) { throw 'Invalid revision, version or channel.' }
    $Channel=if ($Channel -eq 'Beta') {'Beta'} else {'Stable'}
    $dir=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Directory)
    if ($dir.StartsWith('\\') -or $PSScriptRoot.StartsWith('\\')) { throw 'Use local directories.' }
    $name="ECC-$Version-win-x64"
    $receiptPath="$dir/ECC-build-receipt.json"
    $manifestPath="$dir/$name.json"
    $zip="$dir/$name.zip"
    foreach ($path in @($receiptPath,$manifestPath,$zip)) {
        $item=Get-Item -LiteralPath $path -Force
        if ($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'Expected regular candidate files.'
        }
    }
    $receipt=[IO.File]::ReadAllText($receiptPath) | ConvertFrom-Json -NoEnumerate
    $sha=(Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($receipt -isnot [pscustomobject] -or $receipt.signed -isnot [bool] -or $receipt.signed -or
        !$Revision.Equals($receipt.revision) -or !$Version.Equals($receipt.version) -or !$sha.Equals($receipt.sha256)) {
        throw 'Unsigned receipt does not match revision, version or package hash.'
    }
    # Match every byte emitted by Build-EccUpdate, including property order and encoding.
    $expected=[ordered]@{
        schema=1; dataSchema=1; version=$Version; channel=$Channel; architecture='win-x64'; minUpdater=1
        file="$name.zip"; length=(Get-Item -LiteralPath $zip).Length; sha256=$sha
    }
    $canonical=[Text.Encoding]::UTF8.GetBytes(($expected | ConvertTo-Json -Compress))
    if ((Get-Item -LiteralPath $manifestPath).Length -ne $canonical.Length) { throw 'Unexpected manifest size.' }
    $bytes=[IO.File]::ReadAllBytes($manifestPath)
    if (![Linq.Enumerable]::SequenceEqual($bytes,$canonical)) { throw 'Manifest differs from expected package metadata.' }

    $pin=[IO.File]::ReadAllText("$PSScriptRoot/../Desktop/Host/Ecc.UpdatePublicKey.pem")
    if ($pin.Contains('PRIVATE KEY') -or !$pin.StartsWith('-----BEGIN PUBLIC KEY-----')) { throw 'Expected a public SPKI pin.' }
    $public=[Security.Cryptography.RSA]::Create()
    $public.ImportFromPem($pin)
    $private=[Security.Cryptography.RSA]::Create()
    try { $private.ImportFromPem($env:ECC_UPDATE_SIGNING_KEY_PEM) }
    catch { throw 'Missing or invalid update signing key.' }
    finally { $env:ECC_UPDATE_SIGNING_KEY_PEM=$null }
    if ($public.KeySize -lt 2048 -or $private.ExportSubjectPublicKeyInfoPem() -cne $public.ExportSubjectPublicKeyInfoPem()) {
        throw 'Signing key does not match the publisher pin.'
    }
    $hash=[Security.Cryptography.HashAlgorithmName]::SHA256
    $padding=[Security.Cryptography.RSASignaturePadding]::Pkcs1
    $signature=$private.SignData($bytes,$hash,$padding)
    if (!$public.VerifyData($bytes,$signature,$hash,$padding)) { throw 'Signature verification failed.' }
    $stream=[IO.File]::Open("$manifestPath.sig",'CreateNew','Write','None')
    try { $stream.Write($signature,0,$signature.Length) } finally { $stream.Dispose() }
    $receipt.signed=$true
    [IO.File]::WriteAllText($receiptPath,($receipt | ConvertTo-Json))
    Write-Host "[CONTEXT] Signed $name ($Channel) at $Revision, SHA256=$sha"
} catch {
    Write-Warning '[ERROR] Signing failed. Discard this candidate.'
    throw
} finally {
    $env:ECC_UPDATE_SIGNING_KEY_PEM=$null
    if ($private) { $private.Dispose() }
    if ($public) { $public.Dispose() }
    Write-Host "[PERF] Manifest signing elapsed $($clock.ElapsedMilliseconds) ms"
}
