using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Text.Json;
using System.Text.RegularExpressions;
using Ecc.Desktop;

var root=Path.GetFullPath(args[0]);
if(!Regex.IsMatch(root,@"\\Desktop\\Host\\obj\\lan10-[a-f0-9]{32}\\data$")||File.Exists(Path.Combine(root,"Config","LanAccounts.json")))
    throw new InvalidOperationException("Expected a fresh test data root.");
var accounts=new LanAccounts(root);
var diagnostics=File.ReadAllText(Path.Combine(root,"Desktop","Web","diagnostics.js"));
DesktopTrace.FailureAssets=diagnostics.Split("const assets='")[1].Split("'")[0].Split(' ');
DesktopTrace.FailureStages=diagnostics.Split("const stages=[")[1].Split("]")[0].Replace("'","").Split(',');
var password=Guid.NewGuid().ToString("N");
void Create(object value)=>accounts.Manage(JsonSerializer.SerializeToElement(value));
Create(new{op="Create",username="local",role="Owner",password});
Create(new{op="Create",username="operator",role="Operator",profiles=new[]{"PZ"},actions=new[]{"status","commands","config","verify"},password});
Create(new{op="Create",username="delegate",role="Administrator",profiles=new[]{"HY"},manageUsers=true,actions=new[]{"status","commands"},password});
var profiles=new Dictionary<string,string>{{"MC","mc"},{"MC2","mc"},{"PZ","pz"},{"PZ2","pz"},{"SPT","spt"},{"HY","hy"}};
using var js=new Process {StartInfo=new ProcessStartInfo("node.exe"){UseShellExecute=false,RedirectStandardInput=true,RedirectStandardOutput=true,CreateNoWindow=true}};
js.StartInfo.ArgumentList.Add(args[1]);
using var gate=new SemaphoreSlim(1);
async Task<string> Dispatch(string action,string prefix,string input,LanGrant grant,Func<bool> valid){
    if(action=="status")return JsonSerializer.Serialize(new{ok=true,servers=profiles.Select(p=>new{
        prefix=p.Key,gameId=p.Value,game=p.Value,name=p.Key,online=false,players=0,capacity=12,status="Offline",revision="fixture",
        joinPassword="PRIVATE_CANARY"}),logs=Array.Empty<object>(),metrics=new{cpu=1,ram=2}});
    if(action!="workspace"||grant.Role!="Owner"||!profiles.ContainsKey(prefix))throw new InvalidOperationException("Invalid dispatch.");
    using var request=JsonDocument.Parse(input);
    if(request.RootElement.GetProperty("family").GetString()!="mods")throw new InvalidOperationException("Unexpected task.");
    await gate.WaitAsync();
    try{
        if(!valid())throw new OperationCanceledException();
        await js.StandardInput.WriteLineAsync(JsonSerializer.Serialize(new{prefix,input}));
        return await js.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(45))??throw new InvalidOperationException("Missing worker reply.");
    }finally{gate.Release();}
}
int port;
using(var probe=new TcpListener(IPAddress.Loopback,0)){probe.Start();port=((IPEndPoint)probe.LocalEndpoint).Port;}
await using var app=new LanConsole(root,accounts,new LanEndpoint("127.0.0.1",port,[],false),Dispatch);
await app.StartAsync(default);
if(app.Url!="https://127.0.0.1:"+port)throw new InvalidOperationException("Unexpected listener.");
if(!js.Start())throw new InvalidOperationException("Could not start fixture browser.");
try{
    await js.StandardInput.WriteLineAsync(JsonSerializer.Serialize(new{root,url=app.Url,password,profiles}));
    await js.WaitForExitAsync().WaitAsync(TimeSpan.FromMinutes(3));
    if(js.ExitCode!=0)throw new InvalidOperationException("Browser fixture failed.");
    if(DesktopTrace.Leaked||!new[]{"DEBUG","CONTEXT","ERROR","PERF"}.All(DesktopTrace.Levels.ContainsKey))
        throw new InvalidOperationException("Missing or unsafe LAN event classes.");
    Console.WriteLine("PASS real loopback HTTPS and four LAN trace categories in a disposable trace collector.");
}finally{
    if(!js.HasExited){js.Kill(entireProcessTree:true);await js.WaitForExitAsync();}
    accounts.Stop();
}
namespace Ecc.Desktop {
    static class DesktopTrace {
        internal static string[] FailureAssets=[],FailureStages=[];
        internal static void BrowserFailure(long page,int request,string action,string reason,string stage,string asset,int elapsed)=>
            Log("ERROR","Interface failure",$"{page} {request} {action} {reason} {stage} {asset}",elapsed);
        internal static readonly System.Collections.Concurrent.ConcurrentDictionary<string,bool> Levels=new();
        internal static volatile bool Leaked;
        internal static void Log(string level,string area,string detail,double? ms=null){
            Levels.TryAdd(level,true);
            if(detail.Contains("PRIVATE_CANARY")||detail.Contains("lan10-")||detail.Contains("game.ini"))Leaked=true;
        }
    }
}
