#requires -Version 7.4
[CmdletBinding()]
param()
$ErrorActionPreference='Stop'
if (Test-Path Env:ECC_UPDATE_SIGNING_KEY_PEM) { throw 'Run this fixture in a shell without a signing key.' }
$hostDir=Join-Path (Split-Path $PSScriptRoot) 'Desktop/Host'
if ($hostDir.StartsWith('\\')) { throw 'Use a local checkout.' }
$source="$hostDir/obj/updates"
$archives=@(Get-ChildItem -LiteralPath $source -Filter 'ECC-*-win-x64.zip' -File)
if ($archives.Count -ne 1) { throw 'Build one unsigned update before running this fixture.' }
$name=$archives[0].BaseName
$manifest=Get-Content -LiteralPath "$source/$name.json" -Raw | ConvertFrom-Json
$receipt=Get-Content -LiteralPath "$source/ECC-build-receipt.json" -Raw | ConvertFrom-Json
if ($receipt.signed -or (Test-Path -LiteralPath "$source/$name.json.sig")) { throw 'Expected unsigned inputs.' }
$work=Join-Path "$hostDir/obj" ('sign-test-'+[guid]::NewGuid().ToString('N'))
$out="$work/updates"
$pin="$work/Desktop/Host/Ecc.UpdatePublicKey.pem"
$signer="$work/Tools/Sign-EccManifest.ps1"
$revision='a'*40
$key=[Security.Cryptography.RSA]::Create(3072)
$other=[Security.Cryptography.RSA]::Create(3072)
function Invoke-FixtureSigning([string]$Commit) {
    try {
        $env:ECC_UPDATE_SIGNING_KEY_PEM=$key.ExportPkcs8PrivateKeyPem()
        & $signer -Directory $out -Version $manifest.version -Channel $manifest.channel -Revision $Commit
    } finally { $env:ECC_UPDATE_SIGNING_KEY_PEM=$null }
}
function Assert-SigningRejected([string]$Commit,[string]$Reason) {
    $failure=$null
    try { Invoke-FixtureSigning $Commit } catch { $failure=$_.Exception.Message }
    if (!$failure -or $failure -notmatch $Reason) { throw "Expected rejection for $Reason. Received '$failure'" }
    if ((Test-Path -LiteralPath "$out/$name.json.sig") -or
        (Get-Content -LiteralPath "$out/ECC-build-receipt.json" -Raw | ConvertFrom-Json).signed) {
        throw "Signing rejection for $Reason left signed output."
    }
}
try {
    foreach ($dir in $out,"$work/Desktop/Host","$work/Tools") { [void][IO.Directory]::CreateDirectory($dir) }
    Copy-Item -LiteralPath "$PSScriptRoot/Sign-EccManifest.ps1" -Destination $signer
    Copy-Item -LiteralPath "$source/$name.zip","$source/$name.json" -Destination $out
    $receipt.revision=$revision
    $receipt | ConvertTo-Json | Set-Content -LiteralPath "$out/ECC-build-receipt.json"
    $bytes=[IO.File]::ReadAllBytes("$out/$name.json")
    $other.ExportSubjectPublicKeyInfoPem() | Set-Content -LiteralPath $pin
    Assert-SigningRejected $revision 'does not match the publisher pin'
    $key.ExportSubjectPublicKeyInfoPem() | Set-Content -LiteralPath $pin
    Assert-SigningRejected ('b'*40) 'receipt does not match revision'
    Invoke-FixtureSigning $revision
    $sig=[IO.File]::ReadAllBytes("$out/$name.json.sig")
    if (!$key.VerifyData($bytes,$sig,[Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pkcs1)) { throw 'Invalid signature over original manifest.' }
    $signed=Get-Content -LiteralPath "$out/ECC-build-receipt.json" -Raw | ConvertFrom-Json
    if (!$signed.signed -or $signed.revision -cne $revision) { throw 'Incorrect signed receipt.' }
    Write-Host 'PASS disposable signature, signed receipt, wrong pin and revision rejection'
} finally {
    $key.Dispose()
    $other.Dispose()
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Force -Recurse }
}
