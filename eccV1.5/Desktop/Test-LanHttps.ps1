# Exercise the production HTTP routes using a disposable loopback-only source copy.
param([switch]$Browser)
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host/obj/lan-https-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path "$test/data/Desktop/Web" -Force | Out-Null
Copy-Item "$PSScriptRoot/Web/remote.*","$PSScriptRoot/Web/lan-users.*" "$test/data/Desktop/Web"
Copy-Item "$PSScriptRoot/Web/reply-library.*","$PSScriptRoot/Web/embed-editor.*" "$test/data/Desktop/Web"
Copy-Item "$PSScriptRoot/Web/performance.js","$PSScriptRoot/Web/performance.css","$PSScriptRoot/Web/personalize.css","$PSScriptRoot/Web/icons.js" "$test/data/Desktop/Web"
Copy-Item "$PSScriptRoot/Web/art.js","$PSScriptRoot/Web/images.js","$PSScriptRoot/Web/landscape.svg" "$test/data/Desktop/Web"
$art=Join-Path (Split-Path $PSScriptRoot) 'Config/Branding/patchy.png'
if(Test-Path -LiteralPath $art){
    [void][IO.Directory]::CreateDirectory("$test/data/Config/Branding")
    Copy-Item -LiteralPath $art -Destination "$test/data/Config/Branding/patchy.png"
}
foreach($name in 'LanEndpoint','LanAccounts','LanTickets'){Copy-Item "$PSScriptRoot/Host/$name.cs" $test}
Copy-Item "$PSScriptRoot/Test-LanHttps.cs" "$test/Program.cs"
$s=Get-Content "$PSScriptRoot/Host/LanConsole.cs" -Raw
$s=$s.Replace('ip?.GetAddressBytes() is','IPAddress.Loopback.Equals(ip) && ip?.GetAddressBytes() is').Replace('[10,_,_,_] or','[127,0,0,1] or').Replace('n.NetworkInterfaceType is NetworkInterfaceType.Ethernet or NetworkInterfaceType.Wireless80211 or NetworkInterfaceType.GigabitEthernet','n.NetworkInterfaceType == NetworkInterfaceType.Loopback')
$s=$s.Replace('o.Listen(nic.Address,Port','o.Listen(IPAddress.Loopback,Port')
if(!$s.Contains('o.Listen(IPAddress.Loopback,Port')){throw 'Loopback fixture guard failed'}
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
dotnet run --project "$test/Probe.csproj" -- "$test/data" "$PSScriptRoot/Test-LanBrowser.cjs" "$Browser"
if($LASTEXITCODE){throw "HTTPS fixture failed in $test"}
