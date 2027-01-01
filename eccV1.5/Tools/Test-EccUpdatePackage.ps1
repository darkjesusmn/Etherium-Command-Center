#requires -Version 7.4
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Zip,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][ValidateSet('Stable','Beta')][string]$Channel
)
$ErrorActionPreference='Stop'
$clock=[Diagnostics.Stopwatch]::StartNew()
$root=Split-Path $PSScriptRoot
. "$PSScriptRoot/EccUpdateBackup.ps1"
Assert-EccToolRoot $root
$hostDir=Join-Path $root 'Desktop/Host'
$work=Join-Path $hostDir ('obj/verify-'+[guid]::NewGuid().ToString('N'))
$prior=@{}
try {
    $path=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Zip)
    if($path -notmatch '^[A-Za-z]:\\' -or [IO.DriveInfo]::new($path.Substring(0,3)).DriveType -ne 'Fixed' -or
        [IO.Path]::GetFileName($path) -cne "ECC-$Version-win-x64.zip"){throw 'Use a local candidate with the expected filename.'}
    $json=[IO.Path]::ChangeExtension($path,'.json')
    foreach($inputPath in $path,$json,"$json.sig"){
        Assert-EccBackupPath $inputPath
        if(![IO.File]::Exists($inputPath)){throw 'Missing local package member.'}
    }
    $inventory=@(Get-EccApplicationPaths $root | ForEach-Object {$_.Replace('\','/')})
    if(Compare-Object @(Get-EccShippedApplicationPaths) $inventory -CaseSensitive){throw 'Incomplete application inventory.'}
    Assert-EccBackupPath $work
    Write-Verbose '[DEBUG] Compiling the trusted desktop verifier with local public keys.'
    $null=New-Item -ItemType Directory -Path $work
    Assert-EccBackupPath $work
    foreach($file in 'EccUpdateVerifier.cs','Ecc.UpdateFiles.txt','Ecc.UpdatePublicKey.pem','Ecc.UpdateNextPublicKey.pem'){
        Assert-EccBackupPath "$hostDir\$file"
        if($file -eq 'Ecc.UpdateNextPublicKey.pem' -and !(Test-Path -LiteralPath "$hostDir/$file")){continue}
        Copy-Item -LiteralPath "$hostDir/$file" -Destination $work
    }
    @"
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net10.0</TargetFramework>
    <RestoreSources>`$(MSBuildProjectDirectory)</RestoreSources>
    <NuGetAudit>false</NuGetAudit>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
  </PropertyGroup>
  <ItemGroup>
    <EmbeddedResource Include="Ecc.Update*" LogicalName="%(Filename)%(Extension)" />
  </ItemGroup>
</Project>
"@ | Set-Content "$work/Check.csproj"
    @"
using Ecc.Desktop;
var manifest=Path.ChangeExtension(args[0],".json");
static byte[] Read(string path) {
    using var f=EccUpdateVerifier.OpenPackageFile(path);
    if(f.Length>65536) throw new InvalidDataException();
    var b=new byte[(int)f.Length];
    f.ReadExactly(b);
    return b;
}
var data=Read(manifest);
EccUpdateVerifier.ValidateManifest(data,Read(manifest+".sig"),args[1],args[2]);
EccUpdateVerifier.ValidatePackage(args[0],data);
"@ | Set-Content "$work/Program.cs"
    foreach($key in 'TEMP','TMP','TMPDIR','DOTNET_CLI_HOME','NUGET_PACKAGES','DOTNET_ADD_GLOBAL_TOOLS_TO_PATH','DOTNET_GENERATE_ASPNET_CERTIFICATE'){
        $prior[$key]=[Environment]::GetEnvironmentVariable($key)
        [Environment]::SetEnvironmentVariable($key,$work)
    }
    $env:DOTNET_GENERATE_ASPNET_CERTIFICATE=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet run --project "$work/Check.csproj" -p:UseSharedCompilation=false -- $path $Version $Channel
    if($LASTEXITCODE){throw 'Offline signature or package checks failed.'}
    Write-Host "[CONTEXT] Verified $Channel $Version against the local trust pins and application inventory."
} catch {
    Write-Warning '[ERROR] Reject this package. Verification did not complete.'
    throw
} finally {
    foreach($key in $prior.Keys){[Environment]::SetEnvironmentVariable($key,$prior[$key])}
    Write-Host "[PERF] Offline verification elapsed $($clock.ElapsedMilliseconds) ms"
}
