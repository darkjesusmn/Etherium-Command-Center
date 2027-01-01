# No interface enumeration, outbound DNS or socket binds. Use a disposable DPAPI store.
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host/obj/lan-endpoint-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $test | Out-Null
Copy-Item "$PSScriptRoot/Host/LanEndpoint.cs" $test
Copy-Item "$PSScriptRoot/Test-LanEndpoint.cs" "$test/Program.cs"
@"
<Project Sdk="Microsoft.NET.Sdk">
 <PropertyGroup>
  <TargetFramework>net10.0-windows</TargetFramework><OutputType>Exe</OutputType>
  <UseWindowsForms>true</UseWindowsForms><ImplicitUsings>enable</ImplicitUsings>
  <Nullable>enable</Nullable><NuGetAudit>false</NuGetAudit><RestoreSources>`$(MSBuildProjectDirectory)</RestoreSources>
 </PropertyGroup>
</Project>
"@ | Set-Content "$test/Probe.csproj"
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet run --project "$test/Probe.csproj" -- "$test/data"
    if($LASTEXITCODE){throw "Endpoint fixture failed in $test"}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
