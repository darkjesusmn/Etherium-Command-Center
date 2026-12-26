using System.Net;
using System.Net.Sockets;
using System.Net.Http;
using System.Net.Http.Json;
using System.Security.Cryptography;
using System.Text.Json;
using Ecc.Desktop;
var root=args[0];
static void Check(bool test,string label){if(!test)throw new Exception(label);}
var accounts=new LanAccounts(root);
var password=Guid.NewGuid().ToString("N");
void Change(object value)=>accounts.Manage(JsonSerializer.SerializeToElement(value));
Change(new{op="Create",username="local",role="Owner",password});
Change(new{op="Create",username="one",role="Operator",profiles=new[]{"MC"},password});
Change(new{op="Create",username="delegate",role="Administrator",profiles=new[]{"MC"},manageUsers=true,password});
Change(new{op="Create",username="media",role="Viewer",password});
Change(new{op="Create",username="two",role="Observer",profiles=new[]{"PZ"},password});
Change(new{op="Create",username="scoped",role="Operator",profiles=new[]{"MC","PZ"},
    actions=new[]{"status","players","config","chat"},overrides=new{MC=new[]{"status","players","config"},PZ=new[]{"status","chat"}},password});
var pending=new LanTickets();
string revision=Guid.NewGuid().ToString("N");
int actions=0;
Task<string> Dispatch(string action,string prefix,string version,LanGrant grant,Func<bool> check){
    if(action=="workspace"){
        using var request=JsonDocument.Parse(version);
        var op=request.RootElement.GetProperty("op").GetString();
        var family=request.RootElement.GetProperty("family").GetString();
        Check(check()&&(grant.Role=="Owner"||grant.Username=="scoped"&&family=="game"&&
            (prefix=="MC"&&op is ("overview" or "players")||prefix=="PZ"&&op=="chat")),"workspace permission");
        var targets=new[]{new{id="123456789012345678",name="fixture-channel",replies=true}};
        object view=op switch{
            "overview"=>new{version=revision,online=prefix=="PZ",tools=new[]{"Server Commands","Item Spawner"},protocols=new[]{"PID"},tabs=new[]{"Commands","Items"},enabled=true},
            "players"=>new{players=new[]{"fixture-player"}},
            "inspect" when family=="launcher"=>new{revision=new string('A',64),settings=new{priority="Normal",ram=8,minRam=2},
                state="Original",forwarding="all",canApply=true,canRestore=false,editable=true},
            "list" when family=="mods"=>new{version=revision,game="mc",page=1,total=0,more=false,editable=false,
                items=Array.Empty<object>(),downloads=Array.Empty<object>()},
            "embeds"=>new{revision,targets,connected=true},
            "embed-send" when family=="integration"&&grant.Role=="Owner"&&
                request.RootElement.GetProperty("args").GetProperty("attachments").GetProperty("image").GetString()?.Length==2796204&&
                request.RootElement.GetProperty("args").GetProperty("attachments").GetProperty("thumbnail").GetString()?.Length==2796204=>new{sent=true},
            "reply-batch" when family=="integration"&&grant.Role=="Owner"&&
                request.RootElement.GetProperty("args").GetProperty("change").GetProperty("rules").GetArrayLength()==1000=>new{saved=true},
            "replies"=>new{revision,targets,aiReady=false,rules=new[]{new{id="fixture-rule",trigger="fixture-trigger",
                enabled=true,match="exact",response="Fixture response",cooldown=30,channelId="",ai=false,embed=(object?)null}}},
            "providers"=>new{providers=new[]{new{provider="local",revision,model="fixture-model",endpoint="http://127.0.0.1:11434",hasKey=true}}},
            "chat" when request.RootElement.GetProperty("args").GetProperty("text").GetString()=="Fixture message"&&
                request.RootElement.GetProperty("args").GetProperty("version").GetString()==revision=>new{outcome="adapter_returned"},
            "catalog"=>new{total=1,entries=new[]{new{label="Example",command="list"}}},
            "schedules"=>new{schedules=Array.Empty<object>(),profiles=new[]{new{prefix="MC",revision=new string('A',64)}}},
            "profile"=>new{revision=new string('A',64),settings=new{auto=true,retries=3}},
            "discord-list"=>new{connected=false,targets=new[]{new{id="123456789012345678",name="fixture-channel"}},messages=Array.Empty<object>()},
            "agents-list"=>new{targets=new[]{new{id="local",name="Fixture LLM"}}},
            _=>throw new InvalidOperationException("Unexpected task in read-only fixture")
        };
        return Task.FromResult(JsonSerializer.Serialize(new{ok=true,view}));
    }
    if(action=="exit-review"){
        Check(grant.Role=="Owner"&&check(),"authorized review");
        return Task.FromResult("{\"ok\":true}");
    }
    if(action=="status")return Task.FromResult(JsonSerializer.Serialize(new{ok=true,
        servers=new[]{"MC","PZ","HY"}.Select(p=>new{prefix=p,name=p,gameId=p.ToLowerInvariant(),revision,configRevision=new string('A',64),online=p=="MC",canStart=true,joinPassword="CANARY",
            game=p=="MC"?"Minecraft":p=="HY"?"Hytale":"Project Zomboid",status=p=="MC"?"Online":"Offline",players=p=="MC"?2:0,capacity=16,uptime=p=="MC"?"00:12:30":"—",
            history=new object[]{new[]{1000,2,3},new[]{2000,4,7},new[]{"CANARY"}}}),
        logs=new[]{new{source="MC",text="mc-start"},new{source="PZ",text="pz-stop"}},
        operations=new[]{"MC","PZ"}.Select(prefix=>new{prefix,action="Restart",state="Scheduled",next=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),command="CANARY"}),
        metrics=new{cpu=10,ram=40,gpu=22,token="CANARY",bot="online",localAi="local",
            samples=Enumerable.Range(0,10).Select(i=>{
                var disks=new[]{new{drive="C:",read=i,write=1,busy=18,free=91,mediaType="SSD",busType="NVMe",path="CANARY"},
                    new{drive="D:",read=i,write=9,busy=52,free=700,mediaType="HDD",busType="SATA",path="CANARY"}};
                return new{time=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()/500*500-(9-i)*500,players=5,disks,
                    host=new{cpu=i+10,cpuName="Fixture CPU",ram=16,ramTotal=32,ramSpeedMts=5600,cpuTemp=42,
                    gpu=23,gpuName="Fixture GPU",gpuClockMhz=2100,gpuTemp=44,vram=3,vramTotal=8,vramClockMhz=1250,
                    networkIn=i,networkOut=i,disks,cpuDetail="CANARY"},disk=disks[0]};
            })}}));
    pending.Issue("job",action,prefix,grant,check);
    actions++;
    return Task.FromResult(JsonSerializer.Serialize(new{ok=true}));
}
int port;
using(var tcp=new TcpListener(IPAddress.Loopback,0)){tcp.Start();port=((IPEndPoint)tcp.LocalEndpoint).Port;}
var endpoint=new LanEndpoint("127.0.0.1",port,["ecc.home.arpa"],true);
endpoint.Save(root);
Check(LanEndpoint.Load(root).Urls.Length==2,"endpoint");
try{(endpoint with {Aliases=["external.example"]}).Validate();throw new Exception("alias");}catch(InvalidDataException){}
var cookies=new CookieContainer();
HttpClient Client(LanConsole app,CookieContainer jar){
    var handler=new HttpClientHandler{CookieContainer=jar,UseProxy=false,
        ServerCertificateCustomValidationCallback=(_,cert,_,_)=>cert?.GetCertHashString(HashAlgorithmName.SHA256)==app.Fingerprint};
    var client=new HttpClient(handler){BaseAddress=new Uri(app.Url)};
    client.DefaultRequestHeaders.Add("Origin",app.Url);
    return client;
}
async Task Login(HttpClient client,string username,bool remember){
    var response=await client.PostAsJsonAsync("/api/login",new{username,password,remember,device="Test browser"});
    Check(response.IsSuccessStatusCode,"login "+response.StatusCode);
    var header=response.Headers.GetValues("Set-Cookie").Single().ToLowerInvariant();
    Check(header.Contains("httponly")&&header.Contains("secure")&&header.Contains("samesite=strict")&&
        header.Contains("max-age")==remember,"cookie policy");
}
string pin;
await using(var app=new LanConsole(root,accounts,endpoint,Dispatch)){
    var stamp=new string('A',64);
    app.PhoneWorker=(prefix,op,body,grant,active,ct)=>{
        Check(grant.Role=="Owner"&&active()&&prefix is "PZ" or "HY","owner session");
        if(op=="review")Check(body.GetProperty("revision").ValueEquals(stamp)&&
            body.GetProperty("mode").ValueEquals(prefix=="PZ"?"empty":"update"),"review pin");
        if(op is "approve" or "cancel")Check(body.GetProperty("id").ValueEquals("test-"+prefix),"review ID");
        var (state,message)=op switch{
            "review"=>("review","Review fixture "+prefix),
            "approve"=>("waiting","Pending fixture "+prefix),
            "cancel"=>("cancelled","Cancelled fixture "+prefix),
            _=>("confirmed","Confirmed fixture "+prefix)
        };
        return Task.FromResult<object>(new{state,message,id="test-"+prefix});
    };
    var disk=stamp;
    app.ConfigWorker=(method,input,current,ct)=>{
        Check(current(),"queued config access");
        using var req=JsonDocument.Parse(input);
        var data=req.RootElement;
        if(method=="Save"){
            Check(data.GetProperty("lanActor").GetString()=="local","authenticated configuration actor");
            Check(data.GetProperty("changes")[0].GetProperty("id").GetString()=="entry_1","approved entry");
            disk=new string('B',64);
        }
        object reply=method switch{
            "List"=>new{ok=true,files=new[]{new{fileId=stamp,name="server.properties",folder="CANARY"}}},
            "Parse"=>new{ok=true,document=new{fields=new[]{
                new{id="entry_1",key="max-players",value=disk==stamp?"10":"12"},new{id="entry_2",key="password",value="CANARY"}}}},
            _=>new{ok=true,document=new{revision=disk,text="CANARY"}}
        };
        return Task.FromResult(JsonSerializer.Serialize(reply));
    };
    await app.StartAsync(default);
    pin=app.Fingerprint;
    if(bool.Parse(args[2])){
        var start=new System.Diagnostics.ProcessStartInfo("node"){UseShellExecute=false,RedirectStandardInput=true,CreateNoWindow=true};
        start.ArgumentList.Add(args[1]);
        start.ArgumentList.Add("--https");
        using var child=System.Diagnostics.Process.Start(start)!;
        await child.StandardInput.WriteLineAsync(JsonSerializer.Serialize(new {url=app.Url,password}));
        child.StandardInput.Close();
        await child.WaitForExitAsync();
        Check(child.ExitCode==0,"Edge integration");
        disk=stamp;
    }
    using var one=Client(app,cookies);
    using var two=Client(app,new());
    Check((int)(await one.PostAsJsonAsync("/api/status",new{})).StatusCode==401,"anonymous");
    await Login(one,"one",true);
    await Login(two,"two",false);
    using var owner=Client(app,new());
    await Login(owner,"local",false);
    Check((int)(await owner.PostAsJsonAsync("/api/timing",new{frames=300,slow=1,elapsed=5000,inputCount=4,inputP95=32})).StatusCode==204,"browser timing");
    var timing=new{frames=300,slow=1,elapsed=5000,inputCount=4,inputP95=32,missed=5,peak=34.5,counts=new[]{1,2,3,4,1,2,3,4,1,2,3,4}};
    Check((int)(await owner.PostAsJsonAsync("/api/timing",timing)).StatusCode==204,"extended browser timing");
    Check(DesktopTrace.Categories.Count==12,"four browser categories across three components");
    Check((int)(await owner.PostAsJsonAsync("/api/timing",timing with{missed=301})).StatusCode==400,"reject invalid frame counts");
    Check((int)(await owner.PostAsJsonAsync("/api/timing",timing with{counts=new[]{-1}})).StatusCode==400,"reject malformed diagnostic counts");
    Check((int)(await one.PostAsJsonAsync("/api/exit-review",new{confirm="review"})).StatusCode==403,"deny operator exit review");
    Check((await owner.PostAsJsonAsync("/api/exit-review",new{confirm="review"})).IsSuccessStatusCode,"owner exit review");
    Task<HttpResponseMessage> Config(HttpClient client,string op,string id="entry_1",string prefix="MC")=>
        client.PostAsJsonAsync("/api/config",new{op,prefix,fileId=stamp,profileRevision=stamp,revision=stamp,id,value="12"});
    Check((int)(await Config(one,"read")).StatusCode==403,"operator config denial");
    foreach(var blocked in new[]{"history","preview","revert"})
        Check((int)(await Config(owner,blocked)).StatusCode==400,"whole-file recovery stays on the desktop");
    foreach(var op in new[]{"list","read"}){
        var reply=await Config(owner,op);
        var body=await reply.Content.ReadAsStringAsync();
        Check(reply.IsSuccessStatusCode&&!body.Contains("CANARY")&&body.Contains(op=="list"?"server.properties":"max-players"),"field isolation");
    }
    Check((int)(await Config(owner,"save","entry_2")).StatusCode==409,"blocked hidden field");
    async Task<int> Batch(string last)=>(int)(await owner.PostAsJsonAsync("/api/config",new{
        op="save",prefix="MC",fileId=stamp,profileRevision=stamp,revision=stamp,
        changes=new[]{new{id="entry_1",value="12"},new{id=last,value="13"}}})).StatusCode;
    Check(await Batch("entry_2")==409&&await Batch("entry_1")==409&&disk==stamp,"atomic hidden and duplicate field rejection");
    Check((await Config(owner,"save")).IsSuccessStatusCode,"saved");
    Check((int)(await Config(owner,"save")).StatusCode==409,"stale revision");
    async Task<string> Status(HttpClient c)=>await (await c.PostAsJsonAsync("/api/status",new{})).Content.ReadAsStringAsync();
    var snapshots=await Task.WhenAll(Status(one),Status(two));
    using var scoped=Client(app,new());
    await Login(scoped,"scoped",false);
    using var scopedStatus=JsonDocument.Parse(await Status(scoped));
    var scopedDevice=scopedStatus.RootElement.GetProperty("workspaceDevice").GetString();
    Check(!string.IsNullOrEmpty(scopedDevice),"optional action grants device binding");
    var scopedRows=scopedStatus.RootElement.GetProperty("servers").EnumerateArray().ToDictionary(x=>x.GetProperty("prefix").GetString()!);
    Check(scopedRows["MC"].TryGetProperty("configRevision",out _)&&!scopedRows["PZ"].TryGetProperty("configRevision",out _),"config revision scope");
    async Task<int> Tool(string family,string op,string prefix)=>(int)(await scoped.PostAsJsonAsync("/api/workspace",
        new{family,op,prefix,device=scopedDevice,id=Guid.NewGuid(),args=new{}})).StatusCode;
    Check(await Tool("game","overview","MC")==200&&await Tool("game","players","MC")==200,"explicit roster grant");
    Check(await Tool("game","players","PZ")==403&&await Tool("game","players","OTHER")==403,"restricted and unassigned profiles");
    Check(await Tool("game","command","MC")==403&&await Tool("game","chat","MC")==403&&await Tool("game","verify","MC")==403,"ungranted tools");
    Check((await scoped.PostAsJsonAsync("/api/workspace",new{family="game",op="chat",prefix="PZ",device=scopedDevice,
        id=Guid.NewGuid(),args=new{version=revision,text="Fixture message",confirmed=true}})).IsSuccessStatusCode&&
        await Tool("game","command","PZ")==403,"chat without console access");
    Check(await Tool("launcher","inspect","MC")==403&&await Tool("mods","list","MC")==403&&await Tool("integration","providers","")==403,"owner-only tools");
    Check((await Config(scoped,"list")).IsSuccessStatusCode&&(int)(await Config(scoped,"list",prefix:"PZ")).StatusCode==403,"explicit config grant");
    using var statusOwner=JsonDocument.Parse(await Status(owner));
    var device=statusOwner.RootElement.GetProperty("workspaceDevice").GetString();
    var task=new{family="game",op="overview",prefix="MC",device,id=Guid.NewGuid(),args=new{}};
    Check((int)(await one.PostAsJsonAsync("/api/workspace",task)).StatusCode==403,"operator denied workspace mutation");
    Check((int)(await owner.PostAsJsonAsync("/api/workspace",task with{device="wrong"})).StatusCode==403,"wrong session");
    Check((int)(await owner.PostAsJsonAsync("/api/workspace",task with{op="shell"})).StatusCode==400,"unlisted task");
    Check((await owner.PostAsJsonAsync("/api/workspace",task)).IsSuccessStatusCode,"owner task");
    Check((int)(await owner.PostAsJsonAsync("/api/workspace",task)).StatusCode==409,"duplicate task");
    var phone=task with{family="phone",op="result",prefix="PZ",id=Guid.NewGuid()};
    Check(await Tool("phone","result","MC")==403,"scoped user denied owner request");
    Check((int)(await owner.PostAsJsonAsync("/api/workspace",phone with{device="wrong"})).StatusCode==403,"wrong phone session");
    Check((await owner.PostAsJsonAsync("/api/workspace",phone)).IsSuccessStatusCode,"phone result");
    Check((int)(await owner.PostAsJsonAsync("/api/workspace",phone)).StatusCode==409,"duplicate phone request");
    // Use explicit lengths just like a browser POST. No connection to Discord.
    async Task<int> Large(string op,object input,string? from=null){
        var json=JsonSerializer.Serialize(new{family="integration",op,prefix="",device=from??device,id=Guid.NewGuid(),args=input});
        using var data=new StringContent(json,System.Text.Encoding.UTF8,"application/json");
        using var response=await (from==null?owner:scoped).PostAsync("/api/workspace",data);
        return (int)response.StatusCode;
    }
    var media=new{attachments=new{image=new string('A',2796204),thumbnail=new string('B',2796204)}};
    Check(await Large("embed-send",media)==200,"dual image envelope");
    Check(await Large("providers",media)==413,"unrelated request body limit");
    var batch=new{change=new{rules=Enumerable.Range(0,1000).Select(n=>new{n,response=new string('x',200)})}};
    Check(await Large("reply-batch",batch)==200,"1,000 rules envelope");
    Check(await Large("reply-batch",batch,scopedDevice)!=200,"scoped cannot submit large rules");
    Console.WriteLine("PASS owner upload and 1,000-rule envelopes, smaller unrelated and non-owner body limits.");
    Check(snapshots[0].Contains("mc-start")&&!snapshots[0].Contains("PZ")&&!snapshots[0].Contains("CANARY"),"operator");
    Check(snapshots[1].Contains("pz-stop")&&!snapshots[1].Contains("MC")&&!snapshots[1].Contains("revision")&&!snapshots[1].Contains("CANARY"),"observer");
    async Task<int> Start(HttpClient c,string prefix)=>(int)(await c.PostAsJsonAsync("/api/action",new{prefix,revision,action="start"})).StatusCode;
    // A burst of dashboard refreshes must not throttle the following control checks.
    for(int i=0;i<85;i++){
        using var refresh=await owner.PostAsJsonAsync("/api/status",new{});
        Check(refresh.IsSuccessStatusCode,"status budget "+refresh.StatusCode);
    }
    var deniedOne=await Start(one,"PZ");
    var deniedTwo=await Start(two,"PZ");
    Check(deniedOne==403&&deniedTwo==403&&actions==0,$"scope {deniedOne}/{deniedTwo}, actions {actions}");
    Check(await Start(one,"MC")==200&&pending.Check("job","Preflight","MC")!=null,"assigned");
    Change(new{op="Revoke",username="one"});
    Check(pending.Check("job","Start","MC")==null,"revoked queued action");
    Check((int)(await one.PostAsJsonAsync("/api/status",new{})).StatusCode==401,"revoked status");
    await Login(one,"one",true);
    Check(await Start(one,"MC")==200&&pending.Check("job","Start","MC")!=null&&pending.Check("job","Start","MC")==null,"one use");
    foreach(var path in new[]{"/frame","/input","/api/export","/api/settings","/api/command","/api/agent","/api/files","/api/jobs"})
        Check((int)(await one.PostAsJsonAsync(path,new{})).StatusCode==404,"route "+path);
    Check((int)(await one.GetAsync("/frame")).StatusCode==404,"mirror");
    two.DefaultRequestHeaders.Remove("Origin");
    Check((int)(await two.PostAsJsonAsync("/api/status",new{})).StatusCode==403,"origin");
    two.DefaultRequestHeaders.Host="unconfigured.home.arpa:"+port;
    Check((int)(await two.GetAsync("/")).StatusCode==403,"host");
}
accounts.Stop();
var moved=root+"-moved";
Directory.Move(root,moved);
accounts=new LanAccounts(moved);
await using(var app=new LanConsole(moved,accounts,LanEndpoint.Load(moved),Dispatch)){
    await app.StartAsync(default);
    Check(pin==app.Fingerprint,"stable identity");
    using var one=Client(app,cookies);
    Check((await one.PostAsJsonAsync("/api/status",new{})).IsSuccessStatusCode,"remembered");
    Check((int)(await one.PostAsJsonAsync("/api/logout",new{})).StatusCode==204,"logout");
    Check((int)(await one.PostAsJsonAsync("/api/status",new{})).StatusCode==401,"signed out");
}
Console.WriteLine("PASS loopback HTTPS, two users, filtered snapshots, action scopes, revocation, one-use queue, origin, host, move, certificate and trusted return");
namespace Ecc.Desktop {
    static class DesktopTrace{
        internal static readonly System.Collections.Concurrent.ConcurrentDictionary<string,bool> Categories=new();
        internal static void Log(string level,string area,string detail,double? ms=null){
            if(detail.StartsWith("Browser device ")&&!detail.Contains("intervals"))
                foreach(var source in new[]{"Navigation","Performance","Browser"})
                    if(detail.Contains(" "+source+" "))Categories.TryAdd(source+level,true);
            if(level=="ERROR")Console.WriteLine(area+" "+detail);
        }
    }
}
