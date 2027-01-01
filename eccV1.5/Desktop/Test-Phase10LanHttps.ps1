# Build a private, loopback-only copy. No production listener, account store,
# user browser profile, downloader or game process is used.
$ErrorActionPreference='Stop'
$obj=(Get-Item -LiteralPath "$PSScriptRoot\Host\obj").FullName
$test=Join-Path $obj ('lan10-'+[guid]::NewGuid().ToString('N'))
$original=@{}
try{
    $web="$test\data\Desktop\Web"
    $null=[IO.Directory]::CreateDirectory($web)
    $null=[IO.Directory]::CreateDirectory("$test\tmp")
    $envs=@{TMP="$test\tmp";TEMP="$test\tmp";DOTNET_CLI_HOME=$test;NUGET_PACKAGES="$test\packages"
        DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false';DOTNET_CLI_TELEMETRY_OPTOUT='1';DOTNET_GENERATE_ASPNET_CERTIFICATE='false';DOTNET_CLI_WORKLOAD_UPDATE_NOTIFY_DISABLE='1'
        DOTNET_NOLOGO='1';PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD='1'}
    $modules=Join-Path (Split-Path (Split-Path (Get-Command node.exe).Source)) 'node_modules'
    if(Test-Path -LiteralPath "$modules\playwright"){$envs.NODE_PATH=$modules}
    foreach($name in $envs.Keys){
        $original[$name]=[Environment]::GetEnvironmentVariable($name)
        [Environment]::SetEnvironmentVariable($name,$envs[$name])
    }
    Get-ChildItem -LiteralPath "$PSScriptRoot/Web" -File | Copy-Item -Destination $web
    foreach($name in 'patchy.png','official-ecc-logo.png'){
        $art=Join-Path (Split-Path $PSScriptRoot) "Config/Branding/$name"
        if(Test-Path -LiteralPath $art){
            $null=[IO.Directory]::CreateDirectory("$test/data/Config/Branding")
            Copy-Item -LiteralPath $art -Destination "$test/data/Config/Branding/$name"
        }
    }
    foreach($file in 'LanEndpoint','LanAccounts'){
        Copy-Item -LiteralPath "$PSScriptRoot\Host\$file.cs" -Destination $test
    }
    Copy-Item -LiteralPath "$PSScriptRoot\Test-Phase10LanHttps.cs" -Destination "$test\Program.cs"
    $source=[IO.File]::ReadAllText("$PSScriptRoot\Host\LanConsole.cs")
    # Same adapter substitution as Test-LanHttps, but accept loopback only.
    $source=$source.Replace('ip?.GetAddressBytes() is','IPAddress.Loopback.Equals(ip) && ip?.GetAddressBytes() is').Replace('[10,_,_,_] or','[127,0,0,1] or')
    $source=$source.Replace('n.NetworkInterfaceType is NetworkInterfaceType.Ethernet or NetworkInterfaceType.Wireless80211 or NetworkInterfaceType.GigabitEthernet','n.NetworkInterfaceType == NetworkInterfaceType.Loopback')
    $source=$source.Replace('o.Listen(nic.Address,Port','o.Listen(IPAddress.Loopback,Port')
    if(!$source.Contains('o.Listen(IPAddress.Loopback,Port') -or !$source.Contains('== NetworkInterfaceType.Loopback') -or
       !$source.Contains('IPAddress.Loopback.Equals(ip)') -or [regex]::Matches($source,'\.Listen\w*\(').Count -ne 1){throw 'Loopback guard changed.'}
    [IO.File]::WriteAllText("$test\LanConsole.cs",$source)
    [IO.File]::WriteAllText("$test\Harness.csproj",@'
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0-windows</TargetFramework><OutputType>Exe</OutputType>
    <UseWindowsForms>true</UseWindowsForms><ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable><NuGetAudit>false</NuGetAudit>
    <RestoreSources>$(MSBuildProjectDirectory)</RestoreSources>
  </PropertyGroup>
  <ItemGroup>
    <EmbeddedResource Include="data/Desktop/Web/lan-users.*" LogicalName="%(Filename)%(Extension)"/>
    <FrameworkReference Include="Microsoft.AspNetCore.App"/>
  </ItemGroup>
</Project>
'@)
    dotnet build "$test\Harness.csproj" -c Release --disable-build-servers --nologo -v:q
    if($LASTEXITCODE){throw 'Could not build disposable LAN harness.'}
    dotnet "$test\bin\Release\net10.0-windows\Harness.dll" "$test\data" "$PSScriptRoot\Test-Phase10LanHttps.cjs"
    if($LASTEXITCODE){throw 'Authenticated loopback regression failed.'}
}finally{
    foreach($name in $original.Keys){[Environment]::SetEnvironmentVariable($name,$original[$name])}
    if([IO.Path]::GetDirectoryName($test) -eq $obj -and [IO.Path]::GetFileName($test) -match '^lan10-[a-f0-9]{32}$' -and
       (Test-Path -LiteralPath $test) -and !((Get-Item -LiteralPath $test).Attributes -band [IO.FileAttributes]::ReparsePoint)){
        Remove-Item -LiteralPath $test -Recurse -Force
    }
}
