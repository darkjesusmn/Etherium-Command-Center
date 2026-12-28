#requires -Version 7.2
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host/obj/update-download-"+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $test | Out-Null
Copy-Item "$PSScriptRoot/Host/EccUpdateDownload.cs","$PSScriptRoot/Host/EccUpdateVerifier.cs" $test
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
$zip=[IO.Compression.ZipFile]::Open("$test/test.zip",'Create')
try {
    foreach ($path in Get-Content "$PSScriptRoot/Host/Ecc.UpdateFiles.txt") {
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
using var client = new HttpClient(fixture);
var progress = new Reporter();
Task<string> Stage(string name, string version = "2.0.0") =>
    EccUpdateDownload.StageAsync(Directory.CreateDirectory(Path.Combine(args[0],name)).FullName,version,"Stable",progress,fixture.Stop.Token,client);
var path = await Stage("valid");
if(EccUpdateDownload.VerifyOffline(path,"Stable",CancellationToken.None)!="2.0.0")throw new Exception("Offline check");
var length = new FileInfo(path).Length;
// Completion includes the public release filename. Intermediate samples may
// include a rate and ETA, but the final sample must never report time left.
var complete = $"Downloading ECC update (100%, {length} of {length} bytes) · ECC-2.0.0-win-x64.zip";
if (!progress.Messages.Contains("Downloading ECC update") ||
    progress.Messages.Count(message => message.StartsWith("Downloading ECC update (100%,", StringComparison.Ordinal)) != 1 ||
    progress.Messages.IndexOf(complete) <= progress.Messages.IndexOf("Downloading ECC update") ||
    progress.Messages.IndexOf(complete) >= progress.Messages.IndexOf("Verifying ECC update"))
    throw new Exception("Expected one complete byte count and release filename before verification.");
Console.WriteLine("PASS download completion includes the exact byte count and public filename before verification");
if (fixture.Requests != 6 || await Stage("valid") != path || fixture.Requests != 6)
    throw new Exception("Cache miss");
File.WriteAllBytes(path,new byte[checked((int)new FileInfo(path).Length)]);
try { EccUpdateDownload.VerifyOffline(path,"Stable",CancellationToken.None); throw new Exception("Offline tamper accepted"); }
catch(InvalidDataException) {}
Console.WriteLine("PASS offline selection and tamper rejection");
await Stage("valid");
if (fixture.Requests != 12 || !File.ReadAllBytes(path).SequenceEqual(File.ReadAllBytes(Path.Combine(args[0],"test.zip"))))
    throw new Exception("Cache corruption");
foreach (var mode in new[]{"version","host","port","http","user","loop","missing","signature","long","short","hash","cancel"})
{
    fixture.Mode = mode;
    int before = fixture.Requests;
    try {
        await Stage(mode,mode=="version"?"../2.0.0":"2.0.0");
        throw new Exception("Unexpected success " + mode);
    }
    catch (OperationCanceledException) when (mode=="cancel") {}
    catch (HttpRequestException) when (mode=="missing") {}
    catch (InvalidDataException) when (mode!="cancel" && mode!="missing") {}
    var directory = Path.Combine(args[0],mode);
    if (Directory.Exists(directory) && Directory.EnumerateFiles(directory,"*",SearchOption.AllDirectories).Any())
        throw new Exception("Leftovers " + mode);
    int expected = mode switch {
        "version"=>0, "host" or "port" or "http" or "user"=>1, "loop" or "signature"=>4, _=>6
    };
    if (fixture.Requests-before != expected) throw new Exception("Unexpected requests " + mode);
}
Console.WriteLine("PASS signed ECC download, cache reuse and repair, redirects, metadata, size, hash, cancellation and cleanup");

sealed class Reporter : IProgress<string>
{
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
dotnet run --project "$test/Test.csproj" -- $test
if($LASTEXITCODE){throw 'Update download fixtures failed'}
