# Exercise the production HTTP routes using a disposable loopback-only source copy.
param([switch]$Browser,[switch]$IndependentSessions)
$ErrorActionPreference='Stop'
# Treat spaces in the installation path literally. Refuse redirected output
# before staging any assets or starting a child process.
$anchor=[IO.Path]::GetFullPath($PSScriptRoot)
if($anchor.StartsWith('\\') -or [IO.DriveInfo]::new([IO.Path]::GetPathRoot($anchor)).DriveType -ne 'Fixed'){throw 'Run the LAN fixture from a local desktop copy.'}
$test=$anchor
foreach($part in 'Host','obj',("lan-https-"+[guid]::NewGuid().ToString('N'))){
    $test=[IO.Path]::GetFullPath([IO.Path]::Combine($test,$part))
    if(!$test.StartsWith($anchor+[IO.Path]::DirectorySeparatorChar) -or
       ((Test-Path -LiteralPath $test) -and ((Get-Item -LiteralPath $test -Force).Attributes -band [IO.FileAttributes]::ReparsePoint))){
        throw 'LAN fixture needs a local output directory inside Desktop/Host/obj.'
    }
}
$web=[IO.Directory]::CreateDirectory([IO.Path]::Combine($test,'data','Desktop','Web'))
# Stage the actual shell and preview files to exercise both authentication and exclusions.
foreach($asset in Get-ChildItem -LiteralPath "$PSScriptRoot/Web" -File){
    [IO.File]::Copy($asset.FullName,[IO.Path]::Combine($web.FullName,$asset.Name))
}
foreach($name in 'patchy.png','official-ecc-logo.png'){
    $art=Join-Path (Split-Path $PSScriptRoot) "Config/Branding/$name"
    if(Test-Path -LiteralPath $art){
        [void][IO.Directory]::CreateDirectory("$test/data/Config/Branding")
        Copy-Item -LiteralPath $art -Destination "$test/data/Config/Branding/$name"
    }
}
foreach($name in 'LanEndpoint','LanAccounts','LanTickets'){Copy-Item "$PSScriptRoot/Host/$name.cs" $test}
Copy-Item "$PSScriptRoot/Test-LanHttps.cs" "$test/Program.cs"
$s=Get-Content "$PSScriptRoot/Host/LanConsole.cs" -Raw
$s=$s.Replace('ip?.GetAddressBytes() is','IPAddress.Loopback.Equals(ip) && ip?.GetAddressBytes() is').Replace('[10,_,_,_] or','[127,0,0,1] or').Replace('n.NetworkInterfaceType is NetworkInterfaceType.Ethernet or NetworkInterfaceType.Wireless80211 or NetworkInterfaceType.GigabitEthernet','n.NetworkInterfaceType == NetworkInterfaceType.Loopback')
$s=$s.Replace('o.Listen(nic.Address,Port','o.Listen(IPAddress.Loopback,Port')
if(!$s.Contains('o.Listen(IPAddress.Loopback,Port') -or !$s.Contains('== NetworkInterfaceType.Loopback') -or
   !$s.Contains('IPAddress.Loopback.Equals(ip)') -or [regex]::Matches($s,'\.Listen\w*\(').Count -ne 1){throw 'Loopback fixture guard failed'}
Set-Content "$test/LanConsole.cs" $s
@"
<Project Sdk="Microsoft.NET.Sdk">
 <PropertyGroup>
  <TargetFramework>net10.0-windows</TargetFramework><OutputType>Exe</OutputType>
  <UseWindowsForms>true</UseWindowsForms><ImplicitUsings>enable</ImplicitUsings>
  <Nullable>enable</Nullable><NuGetAudit>false</NuGetAudit><RestoreSources>`$(MSBuildProjectDirectory)</RestoreSources>
 </PropertyGroup>
 <ItemGroup><EmbeddedResource Include="data/Desktop/Web/lan-users.*" LogicalName="%(Filename)%(Extension)"/><FrameworkReference Include="Microsoft.AspNetCore.App"/></ItemGroup>
</Project>
"@ | Set-Content "$test/Probe.csproj"
$runner=if($IndependentSessions){'Test-PhaseDSessions.cjs'}else{'Test-LanBrowser.cjs'}
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet run --project "$test/Probe.csproj" -- "$test/data" "$PSScriptRoot/$runner" "$($Browser -or $IndependentSessions)"
    if($LASTEXITCODE){throw "HTTPS fixture failed in $test"}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
