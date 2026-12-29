param([switch]$CheckGitHub)
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host\obj\release-feed-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $test | Out-Null
Copy-Item "$PSScriptRoot/Host/EccReleaseFeed.cs" $test
Copy-Item "$PSScriptRoot/Ecc.Version.props" $test
@"
<Project Sdk="Microsoft.NET.Sdk">
  <Import Project="Ecc.Version.props" />
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net10.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <NuGetAudit>false</NuGetAudit>
    <RestoreSources>`$(MSBuildProjectDirectory)</RestoreSources>
  </PropertyGroup>
</Project>
"@ | Set-Content "$test/Test.csproj"
@'
using Ecc.Desktop;
using System.Net;
using System.Reflection;
using System.Text.Json;

var current = Assembly.GetExecutingAssembly().GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion;
var next = int.Parse(current.Split('.')[0]) + 1;
int passed = 0;
object Row(string tag_name, bool prerelease=false, bool draft=false) =>
    new { tag_name, prerelease, draft, body="Notes", html_url="https://invalid.example/" };

async Task Check(string name, bool beta, string tag, bool available, params object[] rows)
{
    using var client = new HttpClient(new FeedHandler(current, HttpStatusCode.OK, JsonSerializer.Serialize(rows)));
    dynamic result = await EccReleaseFeed.CheckAsync(beta, client);
    var url = tag == "" ? "" : "https://github.com/darkjesusmn/Etherium-Command-Center/releases/tag/" + Uri.EscapeDataString(tag);
    if (result.version != tag.TrimStart('v','V') || result.available != available ||
        result.installedVersion != current || result.installable || !result.metadataOnly ||
        result.url != url || result.notes != (tag == "" ? "" : "Notes"))
        throw new Exception(name + " failed " + JsonSerializer.Serialize(result));
    passed++;
}

async Task Reject<T>(string name, HttpStatusCode? status, string payload) where T : Exception
{
    using var client = new HttpClient(new FeedHandler(current, status, payload));
    try { await EccReleaseFeed.CheckAsync(false, client); }
    catch (T error) when (error is not HttpRequestException http || http.StatusCode == status)
    {
        passed++;
        return;
    }
    throw new Exception(name + " unexpectedly succeeded");
}

var newer=$"{next}.0.0";
if (args.Contains("--stable-fixture"))
{
    if (current != "1.5.0") throw new Exception("Expected 1.5.0 fixture assembly");
    var beta = new {
        tag_name="v1.5.1-beta.1", prerelease=true, draft=false, body="Notes",
        assets=new[]{".json",".json.sig",".zip"}.Select(ext=>new {name="ECC-1.5.1-beta.1-win-x64"+ext}).ToArray()
    };
    await Check("stable ignores beta package", false, "", false, beta);
    await Check("opt-in selects complete beta package", true, beta.tag_name, true, beta, Row("v1.5.2"));
    foreach (var missing in beta.assets)
        await Check("incomplete beta missing " + missing.name, true, "v1.5.2", true,
            beta with { assets=beta.assets.Except(new[]{missing}).ToArray() }, Row("v1.5.2"));
}
var assets=new[]{".json",".json.sig",".zip"}.Select(ext=>new {name=$"ECC-{newer}-win-x64{ext}"}).ToArray();
var packaged=new {tag_name="v"+newer, prerelease=false, draft=false, body="Notes", assets};
object Sized(string version, object? size, bool duplicate=false, bool complete=true)
{
    var stem=$"ECC-{version}-win-x64";
    var zip=new {name=stem+".zip",size};
    var files=new List<object>{new {name=stem+".json",size=81},new {name="other.zip",size=99},zip};
    if(complete) files.Add(new {name=stem+".json.sig"});
    if(duplicate) files.Add(zip);
    return new {tag_name="v"+version, prerelease=false, draft=false, assets=files};
}
void Hint(long? expected, params object[] rows)
{
    dynamic selected=EccReleaseFeed.SelectRelease(JsonSerializer.SerializeToElement(rows),false);
    if ((long?)selected.archiveBytes != expected) throw new Exception("Unexpected archive hint " + JsonSerializer.Serialize(selected));
    passed++;
}
Hint(1,Sized(newer,1),Row($"v{next}.2.0"));
Hint(512L<<20,Sized(newer,512L<<20));
Hint(null,packaged);
Hint(null,Sized(newer,12,duplicate:true));
Hint(null,Sized(newer,12,complete:false));
foreach (var invalid in new object?[]{null,0,-1,"123",12.5,true,(512L<<20)+1,ulong.MaxValue})
    Hint(null,Sized("0.1.0",42),Sized(newer,invalid));
await Check("package beats announcement", false,"v"+newer,true,Row($"v{next}.2.0"),packaged);
await Check("package remains selected",false,"v"+newer,true,packaged,Row($"v{next}.2.0"));
await Check("withdrawn",false,"",false,packaged with {draft=true});
await Check("beta excluded",false,"",false,packaged with {prerelease=true});
await Check("no downgrade",false,"v0.1.0",false,Row("v0.1.0"));
await Check("empty", false, "", false);
await Check("legacy", false, "", false, Row("server"), Row("eccV1.5"));
await Check("installed version", true, "v" + current, false, Row("v" + current));
await Check("stable filters", false, "", false,
    Row($"{next}.0.0",true), Row($"{next}.1.0-beta"), Row($"{next}.2.0",false,true));
await Check("beta numeric order", true, $"{next}.0.0-beta.10", true,
    Row($"{next}.0.0-beta.2",true), Row($"{next}.0.0-beta.10",true), Row($"{next}.1.0-01"), Row($"{next}.2.0/../"));
await Check("stable over beta", true, $"{next}.0.0", true, Row($"{next}.0.0-beta",true), Row($"{next}.0.0"));
await Check("numeric minor order", false, $"{next}.10.0", true, Row($"{next}.10.0"), Row($"{next}.9.0"));
await Check("older beta", true, "0.0.0-beta", false, Row("0.0.0-beta", true));
await Check("bad rows", true, "", false, 42, new { tag_name="8.0.0" },
    new { tag_name="9.0.0", draft=false, prerelease="false" }, Row("01.0.0"), Row("1.0.0+" + new string('a',200)));
await Check("untrusted assets", false, $"V{next}.0.0+test", true,
    new { tag_name=$"V{next}.0.0+test", draft=false, prerelease=false, body="Notes",
        assets=new[] { new { name="ECC.zip", browser_download_url="https://invalid.example/ECC.zip" } } });
await Reject<HttpRequestException>("offline", null, "");
await Reject<JsonException>("malformed JSON", HttpStatusCode.OK, "[");
await Reject<JsonException>("non-array", HttpStatusCode.OK, "{}");
await Reject<HttpRequestException>("rate limited", HttpStatusCode.TooManyRequests, "[]");
await Reject<HttpRequestException>("quota exhausted", HttpStatusCode.Forbidden, "[]");
Console.WriteLine($"Release feed fixtures passed ({passed}, installed {current})");
if (args.Contains("--github")) {
    dynamic actual = await EccReleaseFeed.CheckAsync(false);
    Console.WriteLine("GitHub Stable version: " + (actual.version == "" ? "no matching release" : actual.version));
}

sealed class FeedHandler(string version, HttpStatusCode? status, string payload) : HttpMessageHandler
{
    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
    {
        if (request.Method != HttpMethod.Get ||
            request.RequestUri?.AbsoluteUri != "https://api.github.com/repos/darkjesusmn/Etherium-Command-Center/releases?per_page=100" ||
            request.Headers.UserAgent.ToString() != "ECC-Desktop/" + version)
            throw new InvalidOperationException("Unexpected release request");
        if (status is null) throw new HttpRequestException("Offline fixture");
        return Task.FromResult(new HttpResponseMessage(status.Value) { Content = new StringContent(payload) });
    }
}
'@ | Set-Content "$test/Program.cs"
$options=if($CheckGitHub){'--github'}else{'--offline'}
dotnet run --project "$test/Test.csproj" -- $options
if($LASTEXITCODE){throw 'Release feed fixtures failed'}
# Give the Stable simulation its own intermediate files and assembly. A quick
# incremental rebuild can otherwise execute the candidate from the previous run.
$stable=$test+'-stable'
New-Item -ItemType Directory -Path $stable -ErrorAction Stop | Out-Null
foreach($name in 'Test.csproj','Program.cs','Ecc.Version.props','EccReleaseFeed.cs'){
    Copy-Item -LiteralPath "$test/$name" -Destination $stable -ErrorAction Stop
}
dotnet run --project "$stable/Test.csproj" --property:Version=1.5.0 -- --stable-fixture
if($LASTEXITCODE){throw 'Stable client release feed fixtures failed'}
