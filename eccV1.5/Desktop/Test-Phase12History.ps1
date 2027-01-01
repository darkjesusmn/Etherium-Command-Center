# Build the production history and capacity workers in an isolated offline project.
$ErrorActionPreference='Stop'
$base=[IO.Directory]::CreateDirectory("$PSScriptRoot/Host/obj").FullName
$folder=[IO.Directory]::CreateDirectory((Join-Path $base ('ECC-H05-'+[guid]::NewGuid().ToString('N')))).FullName
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    Copy-Item -LiteralPath "$PSScriptRoot/Host/PerformanceHistory.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Host/ResourcePlanning.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Test-Phase12History.cs" -Destination $folder
    $guards=& "$PSScriptRoot/Test-StorageGuards.ps1" -IncludeDiagnostics
    @"
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using System.Text.Json;
using System.Text;
namespace Ecc.Desktop;
$guards
"@ | Set-Content -LiteralPath "$folder/Guards.cs" -Encoding utf8
    @"
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework>
    <OutputType>Exe</OutputType>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <RestoreSources>$( [System.Security.SecurityElement]::Escape($folder) )</RestoreSources>
    <NuGetAudit>false</NuGetAudit>
  </PropertyGroup>
</Project>
"@ | Set-Content -LiteralPath "$folder/History.csproj" -Encoding utf8
    dotnet run --project "$folder/History.csproj" -- $folder
    if($LASTEXITCODE){ throw 'H05 timeline failed.' }
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
    $resolved=(Resolve-Path -LiteralPath $folder).Path
    if($resolved -eq $folder -and [IO.Path]::GetFileName($resolved) -like 'ECC-H05-*' -and
       [IO.Path]::GetDirectoryName($resolved) -eq $base){
        Remove-Item -LiteralPath $resolved -Force -Recurse
    }
}
