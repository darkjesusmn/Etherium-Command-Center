#requires -Version 7.4
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Zip,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][ValidateSet('Stable','Beta')][string]$Channel
)
$ErrorActionPreference='Stop'
$clock=[Diagnostics.Stopwatch]::StartNew()
$hostDir=Join-Path (Split-Path $PSScriptRoot) 'Desktop/Host'
$work=Join-Path $hostDir ('obj/verify-'+[guid]::NewGuid().ToString('N'))
try {
    $path=(Get-Item -LiteralPath $Zip).FullName
    if($hostDir.StartsWith('\\') -or $path.StartsWith('\\') -or
        [IO.Path]::GetFileName($path) -cne "ECC-$Version-win-x64.zip"){throw 'Use a local candidate with the expected filename.'}
    Write-Verbose '[DEBUG] Compiling the trusted desktop verifier with local public keys.'
    [void][IO.Directory]::CreateDirectory($work)
    foreach($file in 'EccUpdateVerifier.cs','Ecc.UpdateFiles.txt','Ecc.UpdatePublicKey.pem','Ecc.UpdateNextPublicKey.pem'){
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
    using var f=File.OpenRead(path);
    if(f.Length>65536) throw new InvalidDataException();
    var b=new byte[(int)f.Length];
    f.ReadExactly(b);
    return b;
}
var data=Read(manifest);
EccUpdateVerifier.ValidateManifest(data,Read(manifest+".sig"),args[1],args[2]);
EccUpdateVerifier.ValidatePackage(args[0],data);
"@ | Set-Content "$work/Program.cs"
    dotnet run --project "$work/Check.csproj" -- $path $Version $Channel
    if($LASTEXITCODE){throw 'Offline signature or package checks failed.'}
    Write-Host "[CONTEXT] Verified $Channel $Version against the local trust pins and application inventory."
} catch {
    Write-Warning '[ERROR] Reject this package. Verification did not complete.'
    throw
} finally {
    Write-Host "[PERF] Offline verification elapsed $($clock.ElapsedMilliseconds) ms"
}
