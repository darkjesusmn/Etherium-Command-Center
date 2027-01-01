# Build only the native scheduler, local path guard and journal. The adapter is simulated.
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ('Host/obj/phase12-maintenance-'+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $test | Out-Null
Copy-Item "$PSScriptRoot/Host/MaintenancePlan.cs","$PSScriptRoot/Host/DesktopTrace.cs","$PSScriptRoot/Host/DiagnosticExports.cs","$PSScriptRoot/Test-Phase12Maintenance.cs" $test
$guards=& "$PSScriptRoot/Test-StorageGuards.ps1"
@"
using Microsoft.Win32.SafeHandles;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
namespace Ecc.Desktop;
$guards
"@ | Set-Content -LiteralPath "$test/StorageGuards.cs"
@'
<Project Sdk="Microsoft.NET.Sdk">
<PropertyGroup>
  <TargetFramework>net10.0</TargetFramework>
  <OutputType>Exe</OutputType>
  <ImplicitUsings>enable</ImplicitUsings>
  <Nullable>enable</Nullable>
  <NuGetAudit>false</NuGetAudit>
  <RestoreSources>$(MSBuildProjectDirectory)</RestoreSources>
</PropertyGroup>
</Project>
'@ | Set-Content -LiteralPath "$test/Maintenance.csproj"
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet build "$test/Maintenance.csproj" --disable-build-servers -clp:ErrorsOnly
    if($LASTEXITCODE){throw "Maintenance build failed in $test"}
    dotnet "$test/bin/Debug/net10.0/Maintenance.dll" "$test/Fixture"
    if($LASTEXITCODE){throw "Maintenance fixture failed in $test"}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
}
