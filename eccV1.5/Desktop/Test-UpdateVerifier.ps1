$ErrorActionPreference='Stop'
$sourceList="$PSScriptRoot/../Source.txt"
if(!(Test-Path -LiteralPath $sourceList)){$sourceList="$PSScriptRoot/../Docs/Phase1-Git/Source.txt"}
$web=@(Get-Content -LiteralPath $sourceList | Where-Object {$_ -cmatch '^Desktop/Web/[\w.-]+\.(js|css|html|svg)$'})
$overlay=@(Get-Content "$PSScriptRoot/Host/Ecc.UpdateFiles.txt" | Where-Object {$_ -like 'Desktop/Web/*'})
$runtime=Get-Content "$PSScriptRoot/../Packaging/RuntimeFiles.json" -Raw | ConvertFrom-Json
$package=@($runtime.Files.Target | ForEach-Object {$_.Replace('\','/')} | Where-Object {$_ -like 'Desktop/Web/*'})
if((Compare-Object $web $overlay -CaseSensitive) -or (Compare-Object $web $package -CaseSensitive)){
    throw 'Web assets differ between the source, offline runtime and update inventories.'
}
$test=Join-Path $PSScriptRoot ("Host\obj\update-verifier-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $test | Out-Null
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    Copy-Item "$PSScriptRoot/Host/EccUpdateVerifier.cs" $test
    @"
<Project Sdk="Microsoft.NET.Sdk">
  <ItemGroup><EmbeddedResource Include="$PSScriptRoot/Host/Ecc.UpdateFiles.txt" LogicalName="Ecc.UpdateFiles.txt" /></ItemGroup>
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net10.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <NuGetAudit>false</NuGetAudit>
    <RestoreSources>`$(MSBuildProjectDirectory)</RestoreSources>
  </PropertyGroup>
  <ItemGroup Condition="'`$(NoKey)' != 'true'">
    <EmbeddedResource Include="next.pem" LogicalName="Ecc.UpdateNextPublicKey.pem" Condition="'`$(SingleKey)' != 'true'"/>
    <EmbeddedResource Include="public.pem" LogicalName="Ecc.UpdatePublicKey.pem"/>
  </ItemGroup>
</Project>
"@ | Set-Content "$test/Test.csproj"
    @'
using System.Security.Cryptography;
using System.Text;
Directory.SetCurrentDirectory(args[0]);
using var rsa=RSA.Create(2048);
File.WriteAllText("public.pem",rsa.ExportSubjectPublicKeyInfoPem());
var json="""{"schema":1,"dataSchema":1,"version":"1.5.1","channel":"Stable","architecture":"win-x64","minUpdater":1,"file":"ECC-1.5.1-win-x64.zip","length":123,"sha256":"HASH"}""".Replace("HASH",new string('0',64));
using var next=RSA.Create(2048);
File.WriteAllText("next.pem",next.ExportSubjectPublicKeyInfoPem());
File.WriteAllBytes("next.sig",next.SignData(Encoding.UTF8.GetBytes(json),HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1));
int i=0;
foreach(var value in new[]{json,json.Replace("{","{\"schema\":1,"),json.Replace("win-x64","win-arm64"),json.Replace("123","0"),json.Replace("minUpdater\":1","minUpdater\":2"),json.Replace("Stable","Beta").Replace("1.5.1","1.5.1-beta.1"),json.Replace("dataSchema\":1","dataSchema\":2"),json.Replace("\"dataSchema\":1,","")}) {
    var bytes=Encoding.UTF8.GetBytes(value);
    File.WriteAllBytes($"{i}.json",bytes);
    File.WriteAllBytes($"{i}.sig",rsa.SignData(bytes,HashAlgorithmName.SHA256,RSASignaturePadding.Pkcs1));
    i++;
}
'@ | Set-Content "$test/Program.cs"
    dotnet run --project "$test/Test.csproj" -p:NoKey=true -- $test
    if($LASTEXITCODE){throw 'Fixture signing failed'}
    @'
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using static Ecc.Desktop.EccUpdateVerifier;
Directory.SetCurrentDirectory(args[0]);
void Reject(Action check) {
    try { check(); }
    catch (Exception e) when (e is InvalidDataException or JsonException) { return; }
    throw new Exception("Accepted invalid update");
}
byte[] Read(int i,string ext) => File.ReadAllBytes($"{i}.{ext}");
long Verify(int i=0,string v="1.5.1",string channel="Stable") => ValidateManifest(Read(i,"json"),Read(i,"sig"),v,channel);
long Rotate() => ValidateManifest(Read(0,"json"),File.ReadAllBytes("next.sig"),"1.5.1","Stable");
if (args.Length > 1 && args[1]=="single") {
    Reject(()=>Rotate());
    if(Verify()!=123) throw new Exception("Primary key failed");
    Console.WriteLine("PASS unenrolled key rejected"); return;
}
if (args.Length > 1) {
    try { Verify(); }
    catch (InvalidOperationException ex) when (ex.Message.Contains("no trusted update key")) { Console.WriteLine("PASS missing key"); return; }
    throw new Exception("Accepted unpinned manifest");
}
Reject(()=>Verify(6)); Reject(()=>Verify(7));
if (Rotate()!=123 || Verify()!=123 || Verify(5,"1.5.1-beta.1","Beta")!=123) throw new Exception("Length");
for(int i=1;i<=4;i++) Reject(()=>Verify(i));
Reject(()=>Verify(v:"1.5.2"));
Reject(()=>Verify(channel:"Beta"));
Reject(()=>ValidateManifest(Read(0,"json"),Read(5,"sig"),"1.5.1","Stable"));
const string host="Desktop/Host/bin/Portable/Ecc.Desktop.dll";
using var inventory = new StreamReader(typeof(Ecc.Desktop.EccUpdateVerifier).Assembly.GetManifestResourceStream("Ecc.UpdateFiles.txt")!);
var paths=inventory.ReadToEnd().Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries);
if(paths.Length!=176 || !paths.Contains("Desktop/MinecraftInventory.ps1") || !paths.Contains(host) || !paths.Contains("Desktop/ModStaging.ps1") ||
   !paths.Contains("Desktop/Web/history.js") || !paths.Contains("Desktop/Web/maintenance.js") ||
   !paths.Contains("Desktop/Web/planning.js") || !paths.Contains("Desktop/Web/planning.css") ||
   !paths.Contains("Desktop/Web/embed-editor.js") || !paths.Contains("Desktop/Web/embed-editor.css") ||
   !paths.Contains("Desktop/Web/reply-library.js") || !paths.Contains("Desktop/Web/reply-library.css") ||
   !paths.Contains("Desktop/ModHistory.ps1") || !paths.Contains("Desktop/ModProvider.ps1") ||
   !paths.Contains("Desktop/Web/mod-view.js") || !paths.Contains("Desktop/Web/mod-view.css") ||
   !paths.Contains("Desktop/ModTransaction.ps1") || !paths.Contains("Desktop/Web/mod-plan.js"))
    throw new Exception("Incomplete inventory");
byte[] Pack(string? replacement=host, int attributes=0, string target=host, bool empty=false, bool extra=false) {
    using(var stream=File.Create("test.zip"))
    using(var zip=new ZipArchive(stream,ZipArchiveMode.Create)) {
        foreach(var path in paths) {
            if(path==target && replacement==null) continue;
            var entry=zip.CreateEntry(path==target ? replacement! : path);
            if(path==target) entry.ExternalAttributes=attributes;
            if(path!=target || !empty) entry.Open().DisposeWithByte();
        }
        if(extra) zip.CreateEntry("Desktop/Extra.ps1").Open().DisposeWithByte();
    }
    var data=File.ReadAllBytes("test.zip");
    return JsonSerializer.SerializeToUtf8Bytes(new {schema=1,dataSchema=1,version="1.5.1",channel="Stable",architecture="win-x64",minUpdater=1,file="ECC-1.5.1-win-x64.zip",length=data.Length,sha256=Convert.ToHexString(SHA256.HashData(data))});
}
var valid=Pack();
ValidatePackage("test.zip",valid);
var altered=File.ReadAllBytes("test.zip");
altered[0]^=1;
File.WriteAllBytes("test.zip",altered);
Reject(()=>ValidatePackage("test.zip",valid));
File.AppendAllText("test.zip","x");
Reject(()=>ValidatePackage("test.zip",valid));
foreach(var p in new[]{"Desktop/Start-Preview.ps1","Desktop/Extra.ps1",host.ToLowerInvariant(),"Desktop/Web/../a.js","Desktop/Web/CON.js","Desktop/Web/x:ads.js","Desktop/Web/x\\a.js","/Desktop/Web/a.js","Profiles/a.ps1","Desktop/Test-X.ps1","Desktop/Host/Data/x.json","Modules/a.json","Modules/HardwareSensors/x.dll"})
    Reject(()=>ValidatePackage("test.zip",Pack(p)));
Reject(()=>ValidatePackage("test.zip",Pack(host,unchecked((int)0xA0000000))));
foreach(var path in new[]{host,"Desktop/Web/settings.js","Desktop/Start-Preview.ps1","Modules/ServerManager.psm1"}) {
    Reject(()=>ValidatePackage("test.zip",Pack(null,target:path)));
    Reject(()=>ValidatePackage("test.zip",Pack(path,target:path,empty:true)));
}
Reject(()=>ValidatePackage("test.zip",Pack(extra:true)));
Console.WriteLine("PASS signed manifest, package integrity and ZIP restrictions");
static class Helpers { public static void DisposeWithByte(this Stream s) { using(s) s.WriteByte(1); } }
'@ | Set-Content "$test/Program.cs"
    dotnet run --project "$test/Test.csproj" -- $test
    if($LASTEXITCODE){throw 'Verifier tests failed'}
    dotnet run --project "$test/Test.csproj" -p:SingleKey=true -- $test single
    if($LASTEXITCODE){throw 'Single key test failed'}
    dotnet run --project "$test/Test.csproj" -p:NoKey=true -- $test noKey
    if($LASTEXITCODE){throw 'Missing key test failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
    if((Split-Path $test -Parent) -eq (Join-Path $PSScriptRoot 'Host\obj') -and (Split-Path $test -Leaf) -match '^update-verifier-[0-9a-f]{32}$'){
        Remove-Item -LiteralPath $test -Recurse -Force
    }
}
