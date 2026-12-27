#requires -Version 7.4
# Offline by default. A separately authorized invocation can create a draft only.
[CmdletBinding(SupportsShouldProcess,ConfirmImpact='High')]
param(
    [Parameter(Mandatory)][string]$ArtifactDirectory,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{40}$')][string]$Revision,
    [switch]$CreateDraft
)
$ErrorActionPreference='Stop'
$clock=[Diagnostics.Stopwatch]::StartNew()
try {
    Write-Verbose '[DEBUG] Checking the build receipt against the reviewed revision and local version.'
    $root=Split-Path $PSScriptRoot
    $dir=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArtifactDirectory)
    if($dir.StartsWith('\\')){throw 'Use a local artifact directory.'}
    $version=([xml](Get-Content "$root/Desktop/Ecc.Version.props" -Raw)).Project.PropertyGroup.Version
    if($version -cnotmatch '^\d+\.\d+\.\d+(-beta\.\d+)?$'){throw 'Unexpected release version.'}
    $beta=$version.Contains('-beta.')
    $channel=if($beta){'Beta'}else{'Stable'}
    $receipt=Get-Content -LiteralPath (Join-Path $dir 'ECC-build-receipt.json') -Raw | ConvertFrom-Json
    if($receipt.signed -isnot [bool] -or !$receipt.signed -or $receipt.revision -cne $Revision -or $receipt.version -cne $version){
        throw 'Expected a signed workflow artifact for the exact reviewed revision and version.'
    }
    $stem=Join-Path $dir "ECC-$version-win-x64"
    $assets=@("$stem.zip","$stem.json","$stem.json.sig")
    foreach($file in $assets){
        if((Get-Item -LiteralPath $file).Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Linked assets are not allowed.'}
    }
    # The verifier compiles in obj. Isolate its scratch writes from the
    # upload's Confirm and WhatIf preferences, including during rehearsal.
    & "$PSHOME/pwsh.exe" -NoProfile -NonInteractive -File "$PSScriptRoot/Test-EccUpdatePackage.ps1" -Zip $assets[0] -Version $version -Channel $channel
    if($LASTEXITCODE){throw 'Package verification failed.'}
    if((Get-FileHash -LiteralPath $assets[0]).Hash -ne $receipt.sha256){throw 'Receipt hash mismatch.'}
    Write-Host "[CONTEXT] Verified three $channel assets for v$version. Only a draft can be created."
    if(!$CreateDraft){return}
    $repo='darkjesusmn/Etherium-Command-Center'
    if($PSCmdlet.ShouldProcess("$repo v$version at $Revision",'Upload verified assets to a private release draft')){
        $options=@('release','create',"v$version",'--repo',$repo,'--target',$Revision,'--draft','--title',"ECC v$version",'--generate-notes')
        if($beta){$options+='--prerelease'}
        & gh @options @assets
        if($LASTEXITCODE){throw 'Draft creation failed. Inspect any partial draft before retrying.'}
        Write-Host '[CONTEXT] Draft created. Review the three assets and notes before separate publication approval.'
    }
} catch {
    Write-Warning '[ERROR] Release preparation did not finish. Do not publish.'
    throw
} finally {
    Write-Host "[PERF] Release preparation elapsed $($clock.ElapsedMilliseconds) ms"
}
