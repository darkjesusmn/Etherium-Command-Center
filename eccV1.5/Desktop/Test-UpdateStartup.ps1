$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host\obj\update-startup-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $test | Out-Null
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    Copy-Item "$PSScriptRoot/Host/EccUpdates.cs" $test
    $guards=& "$PSScriptRoot/Test-StorageGuards.ps1" -IncludeDiagnostics
    @"
using Microsoft.Win32.SafeHandles;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
namespace Ecc.Desktop;
$guards
"@ | Set-Content "$test/StorageGuards.cs"
    @'
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net10.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <NuGetAudit>false</NuGetAudit>
    <RestoreSources>$(MSBuildProjectDirectory)</RestoreSources>
  </PropertyGroup>
</Project>
'@ | Set-Content "$test/Test.csproj"
    @'
using Ecc.Desktop;
using System.Threading.Channels;

static void Assert(bool condition,string detail) {
    if(!condition) throw new Exception(detail);
}
static async Task Until(Func<bool> condition) {
    using var deadline = new CancellationTokenSource(10000);
    while(!condition()) await Task.Delay(20,deadline.Token);
}
var root=args[0];
var waits=Channel.CreateUnbounded<(TimeSpan interval,TaskCompletionSource advance)>();
Task Delay(TimeSpan interval,CancellationToken token) {
    var advance=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
    waits.Writer.TryWrite((interval,advance));
    return advance.Task.WaitAsync(token);
}
async Task<TaskCompletionSource> Expect(TimeSpan expected) {
    var tick=await waits.Reader.ReadAsync().AsTask().WaitAsync(TimeSpan.FromSeconds(5));
    Assert(tick.interval==expected,$"Expected {expected}, got {tick.interval}");
    return tick.advance;
}
var startup=TimeSpan.FromSeconds(2);
var periodic=TimeSpan.FromHours(6);
using var stop=new CancellationTokenSource();
try {
    var first=new EccUpdates(root,stop.Token,Delay);
    await first.Check();
    Assert(EccReleaseFeed.calls==0,"Premature check");
    first.Start();
    first.Start();
    var initial=await Expect(startup);
    Assert(EccReleaseFeed.calls==0,"Check before startup delay");
    initial.SetResult();
    await Expect(periodic);
    Assert(first.Status is {ready:true,automatic:true,channel:"Stable",error:false}
        && EccUpdateDownload.channels.SequenceEqual(new[]{"Stable"}),"Startup check");
    Assert(first.Status is {archiveBytes:100,expandedBytes:300},"Lost verified size");
    var initialSuccess=first.Status.lastSuccess;
    Assert(initialSuccess!=null && first.Status.history.Length==1 && first.Status.staged,"Initial history");
    await first.SaveAsync("Beta",false,false);
    Assert(first.Status is {archiveBytes:null,expandedBytes:null},"Stale sizes across channels");
    var next=new EccUpdates(root,stop.Token,Delay);
    next.Start();
    await Until(()=>next.Status.ready);
    Assert(next.Status is {automatic:false,download:false,channel:"Beta",error:false}
        && next.Status.lastSuccess==initialSuccess && next.Status.history.Length==1,"Preferences after restart");
    await next.Check(true);
    (await Expect(startup)).SetResult();
    await Expect(periodic);
    Assert(EccReleaseFeed.calls==1,"Disabled startup check contacted feed");
    EccReleaseFeed.mode="wait";
    var running=next.Check(requestId:42);
    await Until(()=>EccReleaseFeed.calls==2);
    await next.Check().WaitAsync(TimeSpan.FromSeconds(1));
    try { await next.SaveAsync("Stable",true); throw new Exception("Saved while busy"); }
    catch(InvalidOperationException) {}
    Assert(EccReleaseFeed.calls==2 && next.Status.busy,"Duplicate check");
    next.Cancel();
    await running.WaitAsync(TimeSpan.FromSeconds(3));
    Assert(DesktopTrace.requests.Where(r=>r.id==42).Select(r=>r.level).SequenceEqual(new[]{"DEBUG","CONTEXT","PERF"}),
        "Cancellation lost desktop request number");
    Assert(next.Status is {busy:false,error:false} && next.Status.message.Contains("cancel",StringComparison.OrdinalIgnoreCase)
        && EccUpdateDownload.channels.Count==1,"Cancellation");
    EccReleaseFeed.mode="offline";
    await next.Check();
    Assert(next.Status is {busy:false,error:true} && EccUpdateDownload.channels.Count==1,"Offline error");
    Assert(next.Status.lastSuccess==initialSuccess && next.Status.history[0].error,"Offline history");
    EccReleaseFeed.mode="ok";
    await next.Check();
    Assert(next.Status.canDownload && next.Status.archiveBytes==98 && EccUpdateDownload.channels.Count==1,"Disabled download");
    await next.Download(43);
    await next.Download();
    Assert(DesktopTrace.requests.Where(r=>r.id==43).Select(r=>r.level).SequenceEqual(new[]{"DEBUG","CONTEXT","PERF"}),
        "Download lost desktop request number");
    Assert(next.Status is {busy:false,error:false,version:"1.5.1-beta.1"} && EccReleaseFeed.calls==4 &&
        EccUpdateDownload.channels.SequenceEqual(new[]{"Stable","Beta"}),"Manual retry");
    File.WriteAllText(Path.Combine(root,"Config","EccUpdates.json"),"{");
    var broken=new EccUpdates(root,stop.Token,Delay);
    broken.Start();
    await Until(()=>broken.Status.ready);
    await broken.Check(true);
    Assert(broken.Status is {error:true,automatic:false} && EccReleaseFeed.calls==4,"Malformed preferences");
    await broken.SaveAsync("Stable",true);
    Assert(broken.Status is {automatic:true,error:false},"Preference recovery");
    EccReleaseFeed.mode="offline";
    var tick=await Expect(startup);
    int count=4;
    foreach(int minutes in new[]{15,30,60,120,240,360,360}) {
        tick.SetResult();
        tick=await Expect(TimeSpan.FromMinutes(minutes));
        Assert(broken.Status.error && EccReleaseFeed.calls==++count,"Scheduled retry");
    }
    EccReleaseFeed.mode="ok";
    tick.SetResult();
    tick=await Expect(periodic);
    Assert(!broken.Status.error && EccReleaseFeed.calls==++count,"Periodic recovery");
    EccReleaseFeed.mode="offline";
    tick.SetResult();
    await Expect(TimeSpan.FromMinutes(15));
    Assert(broken.Status.error && EccReleaseFeed.calls==++count,"Backoff reset");
    EccReleaseFeed.mode="ok";
    await broken.SaveAsync("Stable",true,false);
    await broken.Check(true);
    Assert(broken.Status.canDownload && EccUpdateDownload.channels.Count==3,"Scheduled check only");
    broken.Later();
    await broken.Download();
    Assert(!broken.Status.canDownload && EccUpdateDownload.channels.Count==3,"Later");
    await broken.Check();
    Assert(broken.Status.canDownload && broken.Status.history.Length==12,"Reoffer and history bound");
    File.WriteAllText(Path.Combine(root,"Config","EccUpdates.json"),"""{"channel":"Stable","automatic":false}""");
    var legacy=new EccUpdates(root,stop.Token,Delay);
    legacy.Start();
    await Expect(startup);
    Assert(legacy.Status is {automatic:false,download:true} && legacy.Status.history.SequenceEqual(broken.Status.history)
        && legacy.Status.lastSuccess==broken.Status.lastSuccess,"Legacy defaults and persistent history");
    await legacy.Check();
    Assert(legacy.Status.staged && EccUpdateDownload.channels.Count==4,"Manual check with automatic download");
    Console.WriteLine("PASS independent preferences, manual download, Later, legacy defaults, bounded history and timestamps");
    foreach(var level in new[]{"DEBUG","CONTEXT","ERROR","PERF"})
        Assert(DesktopTrace.requests.Any(r=>r.level==level),"Missing "+level);
    var scheduled=DesktopTrace.requests.Where(r=>r.id>=1_000_000_000).GroupBy(r=>r.id).ToArray();
    Assert(scheduled.Length>=10 && scheduled.All(g=>g.Count(r=>r.level=="DEBUG")==1 && g.Count(r=>r.level=="PERF")==1),
        "Background update request number missing or reused");
    Console.WriteLine("PASS simulated startup delay, periodic checks, retry cap and reset, four trace levels");
    Console.WriteLine("PASS offline startup, preferences, automatic opt-out, single-flight, cancellation, offline error and manual retry");
} finally { stop.Cancel(); }

namespace Ecc.Desktop {
    static class DesktopTrace {
        internal static readonly System.Collections.Concurrent.ConcurrentQueue<(int id,string level)> requests=new();
        internal static void Log(string level,string source,string message,double elapsed=0) {
            const string prefix="ECC Updates · request ";
            if(source.StartsWith(prefix,StringComparison.Ordinal)&&int.TryParse(source.AsSpan(prefix.Length),out int id)
                && id>0 && message.Length>0 && elapsed>=0) requests.Enqueue((id,level));
        }
    }
    static class EccReleaseFeed {
        internal const string Current="1.5.0";
        internal static int calls;
        internal static string mode="ok";
        internal static async Task<object> CheckAsync(bool beta,CancellationToken token) {
            Interlocked.Increment(ref calls);
            if(mode=="wait") await Task.Delay(Timeout.Infinite,token);
            if(mode=="offline") throw new HttpRequestException();
        return new {version=beta?"1.5.1-beta.1":"1.5.1",notes="fixture",available=true,packaged=true,archiveBytes=98};
        }
    }
    static class EccUpdateDownload {
        internal interface IStagingProgress : IProgress<string> { void Verified(long archive,long expanded); }
        internal sealed class CapacityException : IOException { }
        internal static readonly List<string> channels=new();
        internal static Task StageAsync(string root,string version,string channel,IProgress<string> progress,CancellationToken token) {
            token.ThrowIfCancellationRequested();
            channels.Add(channel);
            ((IStagingProgress)progress).Verified(100,300);
            return Task.CompletedTask;
        }
    }
}
'@ | Set-Content "$test/Program.cs"
    dotnet run --project "$test/Test.csproj" -- $test
    if($LASTEXITCODE){throw 'Update startup tests failed'}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
    if((Split-Path $test -Parent) -eq (Join-Path $PSScriptRoot 'Host\obj') -and (Split-Path $test -Leaf) -match '^update-startup-[0-9a-f]{32}$'){
        Remove-Item -LiteralPath $test -Recurse -Force
    }
}
