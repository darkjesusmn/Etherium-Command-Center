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
. "$PSScriptRoot/EccUpdateBackup.ps1"
Assert-EccToolRoot $root
$build=Join-Path $root ('Desktop/Host/obj/update-'+[guid]::NewGuid().ToString('N'))
if (!$OutputDirectory) { $OutputDirectory="$root/Desktop/Host/obj/updates" }
$out=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
# Local builds stay in the checkout's generated output area. The hosted
# workflow also has a dedicated artifact directory on its temporary drive.
$runner=$env:GITHUB_ACTIONS -ceq 'true' -and $env:RUNNER_TEMP -and ![IO.Directory]::Exists("$root\Profiles") -and
    !$out.StartsWith("$root\",[StringComparison]::OrdinalIgnoreCase) -and
    [string]::Equals($out,[IO.Path]::Combine($env:RUNNER_TEMP,'ecc-update'),[StringComparison]::OrdinalIgnoreCase)
if(![string]::Equals([IO.Path]::GetDirectoryName($out),"$root\Desktop\Host\obj",[StringComparison]::OrdinalIgnoreCase) -and !$runner){
    throw 'Choose an empty package directory under Desktop\Host\obj.'
}
Assert-EccBackupPath $out
Assert-EccBackupPath $build
Assert-EccBackupPath "$root\Desktop\Ecc.Version.props"
Assert-EccBackupPath "$PSScriptRoot\Test-EccSourceCheckout.ps1"
if($SdkArchive){Assert-EccBackupPath ($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SdkArchive))}
if ((Test-Path -LiteralPath $out) -and (Get-ChildItem -LiteralPath $out -Force)) { throw 'Use an empty output directory.' }

$version=([xml](Get-Content "$root/Desktop/Ecc.Version.props" -Raw)).Project.PropertyGroup.Version
if($Channel -eq 'Auto'){ $Channel=if($version.Contains('-')){'Beta'}else{'Stable'} }
$Channel=if ($Channel -eq 'Beta') {'Beta'} else {'Stable'}
if ($version.Length -gt 64 -or $version -cnotmatch '^(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?$' -or
    (($Channel -eq 'Beta') -ne $version.Contains('-'))) { throw 'Expected a numeric Stable version or a -beta.N Beta version.' }
$name="ECC-$version-win-x64"
$clock=[Diagnostics.Stopwatch]::StartNew()
$held=@{}
$prior=@{}
function Write-EccCandidate([string]$path,[byte[]]$bytes){
    Assert-EccBackupPath $path
    $stream=[IO.File]::Open($path,'CreateNew','Write','None')
    try{$stream.Write($bytes)}finally{$stream.Dispose()}
}
Write-Verbose "[DEBUG] Building $Channel candidate for $version."
try {
    $list="$root\Source.txt"
    Assert-EccBackupPath $list
    if (!(Test-Path -LiteralPath $list)) {
        $list="$root\Docs\Phase1-Git\Source.txt"
        Assert-EccBackupPath $list
    }
    $inventory=@(Get-EccApplicationPaths $root | ForEach-Object {$_.Replace('\','/')})
    if(Compare-Object @(Get-EccShippedApplicationPaths) $inventory -CaseSensitive){throw 'Incomplete application inventory.'}
    $paths=[ordered]@{}
    foreach ($path in Get-Content -LiteralPath $list) {
        if ($path -cmatch '^(Desktop/(?!Test-)[\w.-]+\.ps1|Desktop/Web/[\w.-]+\.(js|css|html|svg)|Modules/[\w.-]+\.(ps1|psm1|cs))$') {
            $inputPath=[IO.Path]::GetFullPath("$root/$path")
            Assert-EccBackupPath $inputPath
            $paths.Add($path,$inputPath)
        }
    }
    foreach ($required in 'Desktop/Start-Preview.ps1','Desktop/Web/settings.js','Modules/ServerManager.psm1') {
        if (!$paths.Contains($required)) { throw "Missing source input $required" }
    }
    foreach ($file in 'Ecc.Desktop.dll','Ecc.ProfileTypes.dll','Ecc.Desktop.deps.json','Ecc.Desktop.runtimeconfig.json',
        'Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll','WebView2Loader.dll') {
        $paths.Add("Desktop/Host/bin/Portable/$file","$build\$file")
    }
    if (Compare-Object $inventory @($paths.Keys) -CaseSensitive) {throw "Package differs from trusted update inventory."}
    $scratch="$root\Desktop\Host\obj\builder-"+[guid]::NewGuid().ToString('N')
    $null=New-Item -ItemType Directory -Path $scratch
    Assert-EccBackupPath $scratch
    foreach($key in 'TEMP','TMP','TMPDIR','DOTNET_CLI_HOME','NUGET_PACKAGES','DOTNET_GENERATE_ASPNET_CERTIFICATE','DOTNET_ADD_GLOBAL_TOOLS_TO_PATH'){
        $prior[$key]=[Environment]::GetEnvironmentVariable($key)
        [Environment]::SetEnvironmentVariable($key,$scratch)
    }
    $env:DOTNET_GENERATE_ASPNET_CERTIFICATE=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    & "$PSScriptRoot/Test-EccSourceCheckout.ps1" -HostOutputDirectory $build -SdkArchive $SdkArchive
    Assert-EccToolRoot $root
    # Refuse an unreadable, empty or redirected member before opening any
    # archive. Keep handles open without write/delete sharing through the copy.
    foreach($entry in $paths.GetEnumerator()){
        Assert-EccBackupPath $entry.Value
        $held[$entry.Key]=[IO.File]::OpenRead($entry.Value)
        Assert-EccBackupPath $entry.Value
        if(!$held[$entry.Key].Length){throw 'Empty package input.'}
    }
    Assert-EccBackupPath $out
    [void][IO.Directory]::CreateDirectory($out)
    Assert-EccBackupPath $out
    $zip="$out/$name.zip"
    $archive=[IO.Compression.ZipFile]::Open($zip,'Create')
    try {
        foreach ($entry in $paths.GetEnumerator()) {
            $item=$archive.CreateEntry($entry.Key)
            $item.LastWriteTime=[DateTimeOffset]::UnixEpoch.AddYears(30)
            $target=$item.Open()
            try { $held[$entry.Key].CopyTo($target) } finally { $target.Dispose() }
        }
    } finally { $archive.Dispose() }
    $manifest=[ordered]@{
        schema=1; dataSchema=1; version=$version; channel=$Channel; architecture='win-x64'; minUpdater=1
        file="$name.zip"; length=(Get-Item -LiteralPath $zip).Length
        sha256=(Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $bytes=[Text.Encoding]::UTF8.GetBytes(($manifest | ConvertTo-Json -Compress))
    Write-EccCandidate "$out\$name.json" $bytes
    $revision=if ($env:GITHUB_SHA -cmatch "^[a-f0-9]{40}$") {$env:GITHUB_SHA} else {"local"}
    $receipt=[ordered]@{revision=$revision;version=$version;sha256=$manifest.sha256;signed=$false;files=@($paths.Keys)} | ConvertTo-Json
    Write-EccCandidate "$out\ECC-build-receipt.json" ([Text.Encoding]::UTF8.GetBytes($receipt))
    Write-Host "[CONTEXT] Built $name ($Channel), signed=false, files=$($paths.Count), SHA256=$($manifest.sha256) in $out"
} catch {
    Write-Warning "[ERROR] Candidate build failed. Do not distribute this output."
    throw
} finally {
    foreach($stream in $held.Values){$stream.Dispose()}
    foreach($key in $prior.Keys){[Environment]::SetEnvironmentVariable($key,$prior[$key])}
    Write-Host "[PERF] Candidate build elapsed $($clock.ElapsedMilliseconds) ms"
}
