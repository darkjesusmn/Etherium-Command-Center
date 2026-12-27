$ErrorActionPreference='Stop'
. "$PSScriptRoot/PlayerPolicy.ps1"
function Refuse($message){ throw [InvalidOperationException]::new($message) }
$now=[datetime]::UtcNow
$entry=@{DesktopReadyConfirmed=$true;StartTime=$now.AddMinutes(-1)}
$stamp=([datetimeoffset]$now).ToUnixTimeMilliseconds()
foreach($case in 'fresh','occupied','old','expired','future','wrong launch','changed','incomplete','unknown','startup'){
    $entry.DesktopRoster=@{Count=0;Observed=$now;Until=$now.AddSeconds(30)}
    $expected=$stamp
    switch($case){
        'occupied' {$entry.DesktopRoster.Count=1}
        'old' {$entry.DesktopRoster.Observed=$now.AddSeconds(-16);$expected-=16000}
        'expired' {$entry.DesktopRoster.Until=$now}
        'future' {$entry.DesktopRoster.Observed=$now.AddSeconds(2);$expected+=2000}
        'wrong launch' {$entry.StartTime=$now.AddSeconds(1)}
        'changed' {$expected--}
        'incomplete' {$entry.DesktopRoster.Count=$null}
        'unknown' {$entry.DesktopRoster=$null}
        'startup' {$entry.DesktopReadyConfirmed=$false}
    }
    $accepted=$true
    try {Assert-EmptyRoster $entry $expected} catch [InvalidOperationException] {$accepted=$false}
    if($accepted -ne ($case -eq 'fresh')){throw "Unexpected worker decision for $case"}
    $entry.StartTime=$now.AddMinutes(-1)
}
'PASS 10 worker roster gate cases'
$base=[IO.Directory]::CreateDirectory("$PSScriptRoot/Host/obj").FullName
$folder=[IO.Directory]::CreateDirectory((Join-Path $base ('ECC-F02-'+[guid]::NewGuid().ToString('N')))).FullName
try {
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentDelegation.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentTools.cs" -Destination $folder
    # Compile the actual server dispatcher without the WebView desktop class.
    $channel=Get-Content -Raw -LiteralPath "$PSScriptRoot/Host/AgentChannel.cs"
    $channel.Substring(0,$channel.IndexOf('internal sealed partial class DesktopWindow')).Replace('using Microsoft.Web.WebView2.Core;','') |
        Set-Content -LiteralPath "$folder/AgentChannel.cs" -Encoding utf8
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentObservation.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentRecording.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Host/DiagnosticExports.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Host/AgentUpdate.cs" -Destination $folder
    Copy-Item -LiteralPath "$PSScriptRoot/Test-Phase13Policy.cs" -Destination $folder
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
"@ | Set-Content -LiteralPath "$folder/Policy.csproj" -Encoding utf8
    dotnet run --project "$folder/Policy.csproj" -- $folder
    if($LASTEXITCODE){ throw 'F02 policy failed.' }
} finally {
    $resolved=(Resolve-Path -LiteralPath $folder).Path
    if($resolved -eq $folder -and [IO.Path]::GetFileName($resolved) -like 'ECC-F02-*' -and
       [IO.Path]::GetDirectoryName($resolved) -eq $base){
        Remove-Item -LiteralPath $resolved -Force -Recurse
    }
}
