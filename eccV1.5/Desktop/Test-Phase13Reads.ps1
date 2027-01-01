# Build the scoped agent projection in an isolated offline project.
$ErrorActionPreference='Stop'
$base=[IO.Directory]::CreateDirectory("$PSScriptRoot/Host/obj").FullName
$folder=[IO.Directory]::CreateDirectory((Join-Path $base ('ECC-F01-'+[guid]::NewGuid().ToString('N')))).FullName
$previousToolsPath=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentObservation.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Test-Phase13Reads.cs" -Destination $folder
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
"@ | Set-Content -LiteralPath "$folder/Reads.csproj" -Encoding utf8
    dotnet run --project "$folder/Reads.csproj" -- $folder
    if($LASTEXITCODE){ throw 'F01 scoped reads failed.' }
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousToolsPath
    $resolved=(Resolve-Path -LiteralPath $folder).Path
    if($resolved -eq $folder -and [IO.Path]::GetFileName($resolved) -like 'ECC-F01-*' -and
       [IO.Path]::GetDirectoryName($resolved) -eq $base){
        Remove-Item -LiteralPath $resolved -Force -Recurse
    }
}

