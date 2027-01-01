#requires -Version 7.2
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host/obj/update-download-"+[guid]::NewGuid().ToString('N'))
$base=[IO.Path]::GetFullPath("$PSScriptRoot/Host/obj")
foreach($dir in $PSScriptRoot,"$PSScriptRoot/Host",$base){
    if((Test-Path -LiteralPath $dir) -and ((Get-Item -LiteralPath $dir -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)){throw 'Linked fixture directory'}
}
$test=(New-Item -ItemType Directory -Path $test).FullName
try {
Copy-Item "$PSScriptRoot/Host/EccUpdateDownload.cs","$PSScriptRoot/Host/EccUpdateVerifier.cs" $test
$guards=& "$PSScriptRoot/Test-StorageGuards.ps1" -IncludeDiagnostics
"using System.Runtime.InteropServices;using Microsoft.Win32.SafeHandles;using System.Text.Json;using System.Text;namespace Ecc.Desktop;$guards" | Set-Content "$test/Guards.cs"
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
  <ItemGroup><EmbeddedResource Include="test.pem" LogicalName="Ecc.UpdatePublicKey.pem" /></ItemGroup>
</Project>
"@ | Set-Content "$test/Test.csproj"
$inventory=Get-Content "$PSScriptRoot/Host/Ecc.UpdateFiles.txt"
$zip=[IO.Compression.ZipFile]::Open("$test/test.zip",'Create')
try {
    foreach ($path in $inventory) {
        $entry=$zip.CreateEntry($path).Open()
        try { $entry.WriteByte(42) } finally { $entry.Dispose() }
    }
} finally { $zip.Dispose() }
$manifest=@{
    schema=1; dataSchema=1; minUpdater=1; architecture='win-x64'; version='2.0.0'; channel='Stable'
    file='ECC-2.0.0-win-x64.zip'; length=(Get-Item "$test/test.zip").Length
    sha256=(Get-FileHash "$test/test.zip").Hash
} | ConvertTo-Json -Compress
$bytes=[Text.Encoding]::UTF8.GetBytes($manifest)
[IO.File]::WriteAllBytes("$test/test.json",$bytes)
$rsa=[Security.Cryptography.RSA]::Create(2048)
try {
    ("-----BEGIN PUBLIC KEY-----`n" + [Convert]::ToBase64String($rsa.ExportSubjectPublicKeyInfo()) + "`n-----END PUBLIC KEY-----") | Set-Content "$test/test.pem"
    [IO.File]::WriteAllBytes("$test/test.json.sig",$rsa.SignData($bytes,[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1))
} finally { $rsa.Dispose() }
@'
using Ecc.Desktop;
using System.Net;

var fixture = new Fixture(args[0]);
long expanded = long.Parse(args[1]); // One fixture byte per manifest entry.
using var client = new HttpClient(fixture);
var progress = new Reporter();
Task<string> Stage(string name, string version = "2.0.0", Func<string,long>? available = null) =>
    EccUpdateDownload.StageAsync(Directory.CreateDirectory(Path.Combine(args[0],name)).FullName,version,"Stable",progress,fixture.Stop.Token,client,available);
var path = await Stage("valid");
if(EccUpdateDownload.VerifyOffline(path,"Stable",CancellationToken.None)!="2.0.0")throw new Exception("Offline check");
var length = new FileInfo(path).Length;
if(progress.Measured!=(length,expanded))throw new Exception("Verified sizes were not reported");
// Completion includes the public release filename. Intermediate samples may
// include a rate and ETA, but the final sample must never report time left.
var complete = $"Downloading ECC update (100%, {length} of {length} bytes) · ECC-2.0.0-win-x64.zip";
if (!progress.Messages.Contains("Downloading ECC update") ||
    progress.Messages.Count(message => message.StartsWith("Downloading ECC update (100%,", StringComparison.Ordinal)) != 1 ||
    progress.Messages.IndexOf(complete) <= progress.Messages.IndexOf("Downloading ECC update") ||
    progress.Messages.IndexOf(complete) >= progress.Messages.IndexOf("Verifying ECC update"))
    throw new Exception("Expected one complete byte count and release filename before verification.");
Console.WriteLine("PASS download completion includes the exact byte count and public filename before verification");
progress.Measured=default;
if (fixture.Requests != 6 || await Stage("valid",available:_=>throw new Exception("Cache probed")) != path || fixture.Requests != 6 || progress.Measured!=(length,expanded))
    throw new Exception("Cache miss");
File.WriteAllBytes(path,new byte[checked((int)new FileInfo(path).Length)]);
try { EccUpdateDownload.VerifyOffline(path,"Stable",CancellationToken.None); throw new Exception("Offline tamper accepted"); }
catch(InvalidDataException) {}
Console.WriteLine("PASS offline selection and tamper rejection");
await Stage("valid");
if (fixture.Requests != 12 || !File.ReadAllBytes(path).SequenceEqual(File.ReadAllBytes(Path.Combine(args[0],"test.zip"))))
    throw new Exception("Cache corruption");
var local=Directory.CreateDirectory(Path.Combine(args[0],"offline","Requirements","Updates","2.0.0")).FullName;
var target=Path.Combine(local,Path.GetFileName(path));
string[] suffixes={".json",".json.sig",".zip"};
long needed=suffixes.Sum(ext=>new FileInfo(Path.ChangeExtension(path,ext)).Length);
foreach(var ext in suffixes)File.WriteAllText(Path.ChangeExtension(target,ext),"previous"+ext);
void Original(){
    if(Directory.GetFileSystemEntries(local).Length!=3||
       suffixes.Any(ext=>File.ReadAllText(Path.ChangeExtension(target,ext))!="previous"+ext))
        throw new Exception("Offline refusal left a partial cache or scratch file");
}
foreach(long free in new[]{-1,0,needed-1}){
    try{
        EccUpdateDownload.ImportOffline(path,target,"Stable",CancellationToken.None,
            dir=>dir==local?free:throw new Exception("Wrong staging volume"));
        throw new Exception("Offline import admitted without enough space");
    }catch(IOException e) when(e.Message=="Insufficient backup space."){}
    Original();
}
using(var stop=new CancellationTokenSource()){
    try{
        EccUpdateDownload.ImportOffline(path,target,"Stable",stop.Token,_=>{stop.Cancel();return needed;});
        throw new Exception("Cancelled offline import published files");
    }catch(OperationCanceledException){}
    Original();
}
foreach(var ext in suffixes){
    using(var blocked=File.Open(Path.ChangeExtension(target,ext),FileMode.Open,FileAccess.Read,FileShare.Read)){
        try{
            EccUpdateDownload.ImportOffline(path,target,"Stable",CancellationToken.None,_=>needed);
            throw new Exception("Locked offline destination was replaced");
        }catch(IOException e) when((e.HResult&65535)==32){}
    }
    Original();
}
var archiveBytes=File.ReadAllBytes(path);
try{
    File.WriteAllBytes(path,new byte[archiveBytes.Length]);
    try{
        EccUpdateDownload.ImportOffline(path,target,"Stable",CancellationToken.None,_=>needed);
        throw new Exception("Invalid offline archive displaced the cache");
    }catch(InvalidDataException){}
    Original();
}finally{File.WriteAllBytes(path,archiveBytes);}
using(var blocked=File.Open(target,FileMode.Open,FileAccess.Read,FileShare.Read)){
    try{await Stage("offline");throw new Exception("Online repair replaced the locked ZIP");}
    catch(IOException e) when((e.HResult&65535)==32){}
}
Original();
if(fixture.Requests!=18)throw new Exception("Unexpected intercepted requests in cache repair");
var beforeImport=fixture.Requests;
EccUpdateDownload.ImportOffline(path,target,"Stable",CancellationToken.None,_=>needed);
if(Directory.GetFileSystemEntries(local).Length!=3||
   EccUpdateDownload.VerifyOffline(target,"Stable",CancellationToken.None)!="2.0.0"||fixture.Requests!=beforeImport)
    throw new Exception("Offline retry, scratch cleanup or isolation failed");
Console.WriteLine("PASS offline signed triplet space threshold, cancellation, locked manifest/signature/ZIP rollback, tamper refusal and exact-capacity retry");
Console.WriteLine("PASS intercepted download repair preserved prior cache when final ZIP was locked");
foreach (var mode in new[]{"version","host","port","http","user","loop","missing","signature","long","short","hash","low","unknown","cancel"})
{
    fixture.Mode = mode;
    int before = fixture.Requests;
    try {
        await Stage(mode,mode=="version"?"../2.0.0":"2.0.0", dir => {
            if (mode=="signature" || fixture.Requests-before!=4 ||
                dir!=Path.Combine(args[0],mode,"Requirements","Updates","2.0.0"))
                throw new Exception("Wrong capacity check location or order");
            return mode switch { "low"=>length-1, "unknown"=>-1, _=>length };
        });
        throw new Exception("Unexpected success " + mode);
    }
    catch (OperationCanceledException) when (mode=="cancel") {}
    catch (EccUpdateDownload.CapacityException e) when (mode=="low" &&
        progress.Messages.Last()==$"ECC download needs {length} bytes. {length-1} bytes available." &&
        e.Message.Contains("Free space on the ECC drive and retry")) {}
    catch (EccUpdateDownload.CapacityException e) when (mode=="unknown" && e.Message.Contains("Check drive access")) {}
    catch (HttpRequestException) when (mode=="missing") {}
    catch (InvalidDataException) when (mode is not ("cancel" or "missing" or "low" or "unknown")) {}
    var directory = Path.Combine(args[0],mode);
    if (Directory.Exists(directory) && Directory.EnumerateFiles(directory,"*",SearchOption.AllDirectories).Any())
        throw new Exception("Leftovers " + mode);
    int expected = mode switch {
        "version"=>0, "host" or "port" or "http" or "user"=>1, "loop" or "signature" or "low" or "unknown"=>4, _=>6
    };
    if (fixture.Requests-before != expected) throw new Exception("Unexpected requests " + mode);
}
Console.WriteLine("PASS signed ECC download, cache reuse and repair, redirects, metadata, size, hash, cancellation and cleanup");
Console.WriteLine("PASS signed size checked before archive request, insufficient and unknown capacity blocked");

sealed class Reporter : EccUpdateDownload.IStagingProgress
{
    public (long,long) Measured;
    public void Verified(long archive,long expanded)=>Measured=(archive,expanded);
    public List<string> Messages = new();
    public void Report(string text) => Messages.Add(text);
}
sealed class Fixture(string root) : HttpMessageHandler
{
    public string Mode = "";
    public int Requests;
    public readonly CancellationTokenSource Stop = new();
    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
    {
        Requests++;
        const string origin = "https://github.com/darkjesusmn/Etherium-Command-Center/releases/download/v2.0.0/ECC-2.0.0-win-x64";
        const string cdn = "https://release-assets.githubusercontent.com/test";
        var url = request.RequestUri!.AbsoluteUri;
        if (request.Method != HttpMethod.Get || request.Headers.Authorization != null || request.Headers.Contains("Cookie"))
            throw new Exception("Unexpected headers");
        if (url.StartsWith(origin) || Mode=="loop")
        {
            var redirect = new HttpResponseMessage(HttpStatusCode.Found);
            redirect.Headers.Location = new Uri(Mode switch {
                "host"=>"https://release-assets.githubusercontent.com.example.com/test",
                "port"=>"https://release-assets.githubusercontent.com:8443/test",
                "http"=>cdn.Replace("https:","http:"),
                "user"=>cdn.Replace("//","//user@"),
                "loop"=>cdn, _=>cdn+url[origin.Length..]
            });
            return Task.FromResult(redirect);
        }
        if (url != cdn+".zip" && url != cdn+".json" && url != cdn+".json.sig")
            throw new Exception("Unexpected URL");
        var bytes = File.ReadAllBytes(Path.Combine(root,"test"+url[cdn.Length..]));
        if (Mode=="signature" && url.EndsWith(".sig")) bytes[0]^=1;
        if (url.EndsWith(".zip"))
        {
            if (Mode=="missing") return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            if (Mode=="cancel") { Stop.Cancel(); token.ThrowIfCancellationRequested(); }
            if (Mode=="long") Array.Resize(ref bytes,bytes.Length+1);
            if (Mode=="short") Array.Resize(ref bytes,bytes.Length-1);
            if (Mode=="hash") bytes[0]^=1;
        }
        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK){
            Content = new StreamContent(new UnknownLength(bytes))
        });
    }
}
sealed class UnknownLength(byte[] bytes) : MemoryStream(bytes)
{
    public override bool CanSeek => false;
}
'@ | Set-Content "$test/Program.cs"
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet run --project "$test/Test.csproj" --disable-build-servers -- $test $inventory.Count
    if($LASTEXITCODE){throw 'Update download fixtures failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
} finally {
    if((Split-Path (Resolve-Path -LiteralPath $test).Path) -ne $base -or (Split-Path $test -Leaf) -notmatch '^update-download-[a-f0-9]{32}$' -or
       ((Get-Item -LiteralPath $test -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) -or
       (Get-ChildItem -LiteralPath $test -Force -Recurse -Attributes ReparsePoint)){throw 'Unsafe download fixture path'}
    Remove-Item -LiteralPath $test -Recurse -Force
}
