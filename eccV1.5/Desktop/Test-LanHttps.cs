using System.Net;
using System.Net.Sockets;
using System.Net.Http;
using System.Net.Http.Json;
using System.Security.Cryptography;
using System.Text.Json;
using Ecc.Desktop;
var root=args[0];
static void Check(bool test,string label){if(!test)throw new Exception(label);}
// The fixture substitutes the trace sink. Share the staged browser vocabulary
// so the route exercises exactly the indexes shipped with this page.
var diagnostics=File.ReadAllText(Path.Combine(root,"Desktop","Web","diagnostics.js"));
DesktopTrace.FailureAssets=diagnostics.Split("const assets='")[1].Split("'")[0].Split(' ');
DesktopTrace.FailureStages=diagnostics.Split("const stages=[")[1].Split("]")[0].Replace("'","").Split(',');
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
var fixtureStarted=DateTimeOffset.UtcNow.AddSeconds(-750);
var stateFile=Path.GetFileName(args[1])=="Test-PhaseDSessions.cjs"?Path.Combine(root,"running.txt"):null;
object? simulatedOutcome=null;
if(stateFile!=null)File.WriteAllText(stateFile,"MC");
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
            "discord-list"=>new{connected=true,targets=new[]{new{id="123456789012345678",name="fixture-channel"}},
                messages=new[]{new{id="123456789012345678",time=1796126400000L,author="Fixture",text="Fixture incoming"}}},
            "discord-send" when family=="social"&&grant.Role=="Owner"&&
                request.RootElement.GetProperty("args").GetProperty("id").GetString()=="123456789012345678"&&
                request.RootElement.GetProperty("args").GetProperty("text").GetString()=="Fixture Discord message"=>new{sent=true},
            "agents-chat" when family=="social"&&grant.Role=="Owner"&&
                request.RootElement.GetProperty("args").GetProperty("id").GetString()=="local"&&
                request.RootElement.GetProperty("args").GetProperty("text").GetString()=="Fixture AI prompt"=>new{text="Fixture AI response"},
            "agents-list"=>new{targets=new[]{new{id="local",name="Fixture LLM"}}},
            _=>throw new InvalidOperationException("Unexpected task in read-only fixture")
        };
        return Task.FromResult(JsonSerializer.Serialize(new{ok=true,view}));
    }
    if(action=="exit-review"){
        Check(grant.Role=="Owner"&&check(),"authorized review");
        return Task.FromResult("{\"ok\":true}");
    }
    if(action=="status"){
        var running=stateFile==null?"MC":File.ReadAllText(stateFile);
        return Task.FromResult(JsonSerializer.Serialize(new{ok=true,uptimeSec=321,
        servers=new[]{"MC","PZ","HY"}.Select(p=>new{prefix=p,name=p,gameId=p.ToLowerInvariant(),revision,outcome=p=="MC"?simulatedOutcome:null,configRevision=new string('A',64),online=p==running,canStart=true,joinPassword="CANARY",
            game=p=="MC"?"Minecraft":p=="HY"?"Hytale":"Project Zomboid",status=p==running?"Online":"Offline",players=p==running?2:0,capacity=16,uptime=p==running?"00:12:30":"—",started=p==running?fixtureStarted.ToUnixTimeMilliseconds():0L,
            playersObserved=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),playersUntil=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()+30000,
            history=new object[]{new[]{1000,2,3},new[]{2000,4,7},new[]{"CANARY"}}}),
        logs=new object[]{new{source="MC",text="mc-start",time=fixtureStarted.LocalDateTime.ToString("yyyy-MM-dd HH:mm:ss")},new{source="PZ",text="pz-stop"},
            new{system=true,source="Program",text="CANARY",total=3,warnings=1,errors=0,slot=100},
            new{system=true,source="Discord",text="CANARY",total=2,warnings=0,errors=1,slot=100}},
        operations=new[]{"MC","PZ"}.Select(prefix=>new{prefix,action="Restart",state="Scheduled",next=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),command="CANARY"}),
        metrics=new{cpu=10,ram=40,gpu=22,token="CANARY",bot="online",localAi="local",
            samples=Enumerable.Range(0,10).Select(i=>{
                var disks=new[]{new{drive="C:",read=i,write=1,busy=18,free=91,mediaType="SSD",busType="NVMe",path="CANARY"},
                    new{drive="D:",read=i,write=9,busy=52,free=700,mediaType="HDD",busType="SATA",path="CANARY"}};
                return new{time=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()/500*500-(9-i)*500,players=5,disks,ai=new{runnerCount=3,runnerGiB=1.5,requestMs=121,promptTokens=654,outputTokens=7,firstTextMs="CANARY",configured=true,ollama="CANARY",models="CANARY"},
                    host=new{cpu=i+10,cpuName="Fixture CPU",ram=16,ramTotal=32,ramSpeedMts=5600,ramType="DDR5",ramSpeedSource="Configured",ramTimings="36-36-36-76",cpuTemp=42,
                    gpu=23,gpuName="Fixture GPU",gpuClockMhz=2100,gpuTemp=44,vram=3,vramTotal=8,vramClockMhz=1250,
                    networkIn=i,networkOut=i,disks,cpuDetail="CANARY"},disk=disks[0]};
            })}}));
    }
    if(stateFile!=null){
        Check(action=="start"&&prefix=="MC"&&version==revision&&check(),"scoped fixture action");
        simulatedOutcome=new{device=grant.Device,action,revision=version,state="cancelled",privateDetail="CANARY"};
        return Task.FromResult("{\"ok\":true}");
    }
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
    var handler=new HttpClientHandler{CookieContainer=jar,UseProxy=false,AllowAutoRedirect=false,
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
    app.ProgramNotices=()=>[new {id="notice-42",source="Program",level="ERROR",text="Join lookup failed.",time="12:34:00"}];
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
        await child.StandardInput.WriteLineAsync(JsonSerializer.Serialize(new {url=app.Url,password,stateFile}));
        child.StandardInput.Close();
        await child.WaitForExitAsync();
        Check(child.ExitCode==0,"Edge integration");
        if(stateFile!=null){
            Check(File.ReadAllText(stateFile)=="MC","restored initial fixture state");
            Check(simulatedOutcome!=null,"expected simulated action");
            simulatedOutcome=null;
            stateFile=null;
        }
        // Separate browser and direct route budgets without relaxing production limits.
        await Task.Delay(TimeSpan.FromSeconds(61));
        disk=stamp;
    }
    using var one=Client(app,cookies);
    using var two=Client(app,new());
    var html=await one.GetStringAsync("/ecc");
    string[] Linked(string source)=>System.Text.RegularExpressions.Regex.Matches(source,"(?:src|href)=\"([^\"]+\\.(?:js|css|svg))\"")
        .Select(m=>m.Groups[1].Value.TrimStart('/')).Distinct().ToArray();
    var linked=Linked(html);
    Check(linked.Contains("remote.js")&&!linked.Contains("desktop.js"),"LAN login entry point");
    foreach(var name in linked){
        using var response=await one.GetAsync("/"+name);
        var mime=Path.GetExtension(name) switch{".js"=>"text/javascript",".svg"=>"image/svg+xml",_=>"text/css"};
        Check(response.IsSuccessStatusCode&&response.Content.Headers.ContentType?.MediaType==mime&&
            (await response.Content.ReadAsByteArrayAsync()).SequenceEqual(File.ReadAllBytes(Path.Combine(root,"Desktop","Web",name))),name);
    }
    foreach(var (url,name) in new[]{("/patch.png","patchy.png"),("/branding/patch.png","patchy.png"),("/branding/logo.png","official-ecc-logo.png")}){
        var file=Path.Combine(root,"Config","Branding",name);
        using var response=await one.GetAsync(url);
        Check(File.Exists(file)?response.Content.Headers.ContentType?.MediaType=="image/png"&&
            (await response.Content.ReadAsByteArrayAsync()).SequenceEqual(File.ReadAllBytes(file)):response.StatusCode==HttpStatusCode.NotFound,url);
    }
    var blockedAssets=new[]{"/index.html","/remote.html","/browser-preview.js","/settings-preview.js","/Config/Branding/patchy.png","/branding/ECC.ico","/Config/LanAccounts.json","/Host/LanConsole.cs"};
    foreach(var url in blockedAssets)
        Check((await one.GetAsync(url)).StatusCode==HttpStatusCode.NotFound,"private asset "+url);
    async Task CheckSignedOut(){
        using var redirect=await one.GetAsync("/desktop");
        Check(redirect.StatusCode==HttpStatusCode.Found&&redirect.Headers.Location?.OriginalString=="/ecc","login required");
        foreach(var url in new[]{"/desktop.js","/lan-session.js","/tools.js"})
            Check((await one.GetAsync(url)).StatusCode==HttpStatusCode.Unauthorized,"session required for "+url);
    }
    await CheckSignedOut();
    Console.WriteLine($"PASS {linked.Length} LAN web assets, branding routes and private asset denials.");
    Check((int)(await one.PostAsJsonAsync("/api/status",new{})).StatusCode==401,"anonymous");
    await Login(one,"one",true);
    await Login(two,"two",false);
    using var owner=Client(app,new());
    await Login(owner,"local",false);
    using var viewer=Client(app,new());
    await Login(viewer,"media",false);
    foreach(var url in new[]{"/desktop","/lan-session.js","/desktop.js"})
        Check((await viewer.GetAsync(url)).StatusCode==HttpStatusCode.Forbidden,"non-ECC role denied "+url);
    using var desktop=await one.GetAsync("/desktop");
    var document=await desktop.Content.ReadAsStringAsync();
    var web=Path.Combine(root,"Desktop","Web");
    var index=File.ReadAllText(Path.Combine(web,"index.html"));
    var controls=html[(html.IndexOf("<body>",StringComparison.Ordinal)+6)..html.LastIndexOf("</body>",StringComparison.Ordinal)];
    var original=document.Replace("<template id=\"lanControls\">"+controls+"</template>","")
        .Replace("<script defer src=\"lan-session.js\"></script>","");
    Check(desktop.IsSuccessStatusCode&&desktop.Content.Headers.ContentType?.MediaType=="text/html"&&desktop.Headers.CacheControl?.NoStore==true&&
        document.Contains("<template id=\"lanControls\">"+controls+"</template>")&&
        original==index.Replace("<script defer src=\"browser-preview.js\"></script>","").Replace("<script defer src=\"settings-preview.js\"></script>","")&&
        Linked(document).First(n=>n.EndsWith(".js"))=="lan-session.js","desktop document and controls");
    var csp=desktop.Headers.GetValues("Content-Security-Policy").Single();
    var windows=File.ReadAllText(Path.Combine(web,"windows.js")).ReplaceLineEndings("\n");
    var css=System.Text.RegularExpressions.Regex.Match(windows,"style\\.textContent = `([^`]+)`").Groups[1].Value;
    var hash=Convert.ToBase64String(SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(css)));
    Check(css.Length>0&&csp.Contains("'sha256-"+hash+"'")&&!csp.Contains("unsafe-")&&csp.Contains("script-src 'self';")&&
        csp.Contains("frame-ancestors 'none';")&&csp.Contains("connect-src 'self';"),"restricted desktop CSP");
    foreach(var file in Linked(document)){
        using var response=await one.GetAsync("/"+file);
        var source=file=="lan-session.js"?"remote.js":file;
        var mime=Path.GetExtension(file) switch{".js"=>"text/javascript",".svg"=>"image/svg+xml",_=>"text/css"};
        Check(response.IsSuccessStatusCode&&response.Content.Headers.ContentType?.MediaType==mime&&
            (await response.Content.ReadAsByteArrayAsync()).SequenceEqual(File.ReadAllBytes(Path.Combine(web,source))),"desktop asset "+file);
    }
    foreach(var url in blockedAssets)
        Check((await owner.GetAsync(url)).StatusCode==HttpStatusCode.NotFound,"private asset blocked for owner "+url);
    Check((await owner.GetAsync("/desktop?session=denied")).StatusCode==HttpStatusCode.Forbidden,"no token in URL");
    Console.WriteLine($"PASS authenticated desktop, {Linked(document).Length} verified assets, preview exclusion, restricted CSP and access boundaries.");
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
    Check(!scopedStatus.RootElement.GetProperty("canJournal").GetBoolean()&&(int)(await scoped.PostAsJsonAsync("/api/journal",new{})).StatusCode==403,"deny scoped journal");
    var scopedDevice=scopedStatus.RootElement.GetProperty("workspaceDevice").GetString();
    Check(!string.IsNullOrEmpty(scopedDevice),"optional action grants device binding");
    var scopedRows=scopedStatus.RootElement.GetProperty("servers").EnumerateArray().ToDictionary(x=>x.GetProperty("prefix").GetString()!);
    Check(scopedStatus.RootElement.GetProperty("sampledAt").GetInt64()>0&&scopedRows["MC"].GetProperty("started").GetInt64()==fixtureStarted.ToUnixTimeMilliseconds()&&
        !scopedRows["PZ"].TryGetProperty("started",out _),"session clock and profile start time");
    Check(scopedRows["MC"].TryGetProperty("configRevision",out _)&&!scopedRows["PZ"].TryGetProperty("configRevision",out _),"config revision scope");
    async Task<int> Tool(string family,string op,string prefix)=>(int)(await scoped.PostAsJsonAsync("/api/workspace",
        new{family,op,prefix,device=scopedDevice,id=Guid.NewGuid(),args=new{}})).StatusCode;
    Check(await Tool("game","overview","MC")==200&&await Tool("game","players","MC")==200,"explicit roster grant");
    Check(await Tool("game","players","PZ")==403&&await Tool("game","players","OTHER")==403,"restricted and unassigned profiles");
    Check(await Tool("game","command","MC")==403&&await Tool("game","chat","MC")==403&&await Tool("game","verify","MC")==403,"ungranted tools");
    Check((await scoped.PostAsJsonAsync("/api/workspace",new{family="game",op="chat",prefix="PZ",device=scopedDevice,
        id=Guid.NewGuid(),args=new{version=revision,text="Fixture message",confirmed=true}})).IsSuccessStatusCode&&
        await Tool("game","command","PZ")==403,"chat without console access");
    Check(await Tool("performance","Capacity","")==403&&await Tool("performance","History","")==403,"private owner performance");
    Check(await Tool("launcher","inspect","MC")==403&&await Tool("mods","list","MC")==403&&await Tool("integration","providers","")==403,"owner-only tools");
    Check((await Config(scoped,"list")).IsSuccessStatusCode&&(int)(await Config(scoped,"list",prefix:"PZ")).StatusCode==403,"explicit config grant");
    using var statusOwner=JsonDocument.Parse(await Status(owner));
    var hostOps=new System.Collections.Concurrent.ConcurrentQueue<string>();
    app.UpdateWorker=app.AccessWorker=(input,active,ct)=>{
        Check(active()&&!input.TryGetProperty("password",out _),"host worker must receive only approved fields");
        hostOps.Enqueue(input.GetProperty("op").GetString()!);
        return Task.FromResult<object>(new{message="accepted"});
    };
    Check(statusOwner.RootElement.GetProperty("canHost").GetBoolean()&&
        (int)(await scoped.PostAsJsonAsync("/api/host",new{op="UpdateStatus"})).StatusCode==403,"owner-only host settings");
    Check((int)(await owner.PostAsJsonAsync("/api/host",new{op="FinishInstallUpdate"})).StatusCode==400,"internal operation rejected");
    async Task<bool> HostCall(object body){
        using var response=await owner.PostAsJsonAsync("/api/host",body);
        Check(response.IsSuccessStatusCode,"host fixture response "+response.StatusCode);
        using var doc=JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        return doc.RootElement.GetProperty("ok").GetBoolean();
    }
    Check(!await HostCall(new{op="InstallUpdate",version="fixture",password="incorrect password"})&&hostOps.IsEmpty,"password refusal");
    Check(await HostCall(new{op="SaveAccess",ip="192.168.1.5",port=58443,aliases=new[]{"ecc.home.arpa"},autoStart=true,password}),"saved access");
    Check(await HostCall(new{op="InstallUpdate",version="fixture",password}),"authorized install");
    for(int i=0;i<100&&hostOps.Count<3;i++)await Task.Delay(20);
    Check(hostOps.SequenceEqual(new[]{"SaveAccess","InstallUpdate","FinishInstallUpdate"}),"deferred owner handoff");
    Check(await HostCall(new{op="SaveUpdatePreferences",channel="Beta",automatic=true,download=true,password}),"owner preferences");
    Check(await HostCall(new{op="StopAccess",password}),"owner stop");
    for(int i=0;i<100&&hostOps.Count<6;i++)await Task.Delay(20);
    Check(hostOps.Last()=="FinishStopAccess","stop after response");
    Console.WriteLine("PASS owner authorization, password refusal, credential isolation and deferred update dispatch");
    Check(statusOwner.RootElement.GetProperty("canJournal").GetBoolean()&&(await (await owner.PostAsJsonAsync("/api/journal",new{})).Content.ReadAsStringAsync()).Contains("Join lookup failed."),"owner journal details");
    var ownerBoard=statusOwner.RootElement;
    Check(ownerBoard.GetRawText().Contains("Join lookup failed.")&&!ownerBoard.GetRawText().Contains("Program activity")&&
        ownerBoard.GetRawText().Contains("Discord activity")&&snapshots.All(s=>!s.Contains("Join lookup failed.")&&
        !s.Contains("Program activity")&&!s.Contains("Discord activity")),"owner-only redacted program notices");
    Check(ownerBoard.GetProperty("metrics").GetProperty("samples")[0].GetProperty("ai").GetProperty("runnerCount").GetInt32()==3,"owner AI projection");
    var usage=ownerBoard.GetProperty("metrics").GetProperty("samples")[0].GetProperty("ai");
    Check(usage.GetProperty("requestMs").GetInt32()==121&&usage.GetProperty("promptTokens").GetInt32()==654&&
        usage.GetProperty("outputTokens").GetInt32()==7&&!usage.TryGetProperty("firstTextMs",out _),"bounded AI charts");
    var host=ownerBoard.GetProperty("metrics").GetProperty("samples")[0].GetProperty("host");
    Check(host.GetProperty("ramType").ValueEquals("DDR5")&&host.GetProperty("ramTimings").ValueEquals("36-36-36-76")&&
        host.GetProperty("ramSpeedSource").ValueEquals("Configured")&&host.GetProperty("ramSpeedMts").GetInt32()==5600,"LAN RAM hardware");
    Check(!ownerBoard.GetRawText().Contains("CANARY")&&ownerBoard.GetProperty("uptimeSec").GetInt64()==321&&
        host.GetProperty("disks").GetArrayLength()==2&&host.GetProperty("cpuTemp").GetInt32()==42&&
        host.GetProperty("gpuName").ValueEquals("Fixture GPU")&&host.GetProperty("ramTotal").GetInt32()==32,"owner hardware");
    using var restrictedBoard=JsonDocument.Parse(snapshots[0]);
    var row=restrictedBoard.RootElement.GetProperty("servers")[0];
    Check(restrictedBoard.RootElement.GetProperty("metrics").ValueKind==JsonValueKind.Null&&
        restrictedBoard.RootElement.GetProperty("uptimeSec").ValueKind==JsonValueKind.Null&&
        row.GetProperty("playersUntil").GetInt64()>row.GetProperty("playersObserved").GetInt64(),"operator telemetry scope");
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
    // Revoke a real session between the request checks and a synthetic commit.
    // Even a late worker success must not be delivered to the revoked browser.
    var originalWorker=app.ConfigWorker;
    disk=stamp;
    bool reachedSave=false;
    app.ConfigWorker=(method,input,current,ct)=>{
        if(method!="Save")return originalWorker!(method,input,current,ct);
        Check(current(),"assigned user reached final config check");
        reachedSave=true;
        Change(new{op="Revoke",username="scoped"});
        if(current())disk=new string('C',64);
        return Task.FromResult(JsonSerializer.Serialize(new{ok=true,document=new{revision="PRIVATE_LATE_RESULT"}}));
    };
    using(var late=await Config(scoped,"save")){
        Check(reachedSave&&disk==stamp&&late.StatusCode==HttpStatusCode.Unauthorized&&
            !(await late.Content.ReadAsStringAsync()).Contains("PRIVATE_LATE_RESULT"),"revoked config commit or stale receipt");
    }
    app.ConfigWorker=originalWorker;
    Console.WriteLine("PASS revoked at simulated config commit, unchanged fixture and withheld late success.");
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
    await CheckSignedOut();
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
    // Use the second listener's fresh request budget to keep the original
    // authorization and rate-limit checks independent of malformed samples.
    var beforeReports=actions;
    using var owner=Client(app,new());
    await Login(owner,"local",false);
    using var viewer=Client(app,new());
    await Login(viewer,"media",false);
    async Task<int> Report(HttpClient client,object sample){
        using var response=await client.PostAsJsonAsync("/api/timing",sample);
        return (int)response.StatusCode;
    }
    using(var state=JsonDocument.Parse(await (await owner.PostAsJsonAsync("/api/status",new{})).Content.ReadAsStringAsync())){
        var key=state.RootElement.GetProperty("timingSession").GetInt64();
        var remote=Array.IndexOf(DesktopTrace.FailureAssets,"remote.js");
        Check(remote>0,"remote.js asset code");
        var sample=new{frames=300,slow=0,elapsed=5000,inputCount=0,inputP95=0,missed=0,peak=16.6,counts=new int[12],
            timingSession=key,page=1888800012345L,
            failure0=300+remote,operation0=6,reason0=11,request0=2,
            failure1=300,operation1=21,reason1=6,request1=7};
        Check(await Report(owner,new{frames=300,slow=0,elapsed=5000})==204,"legacy 3-field timing");
        Check(await Report(owner,new{sample.frames,sample.slow,sample.elapsed,sample.inputCount,sample.inputP95,
            sample.missed,sample.peak,sample.counts,failure0=100+remote})==204,"legacy failure timing");
        DesktopTrace.Reports.Clear();
        Check(await Report(one,sample)==400,"session mismatch");
        Check(await Report(viewer,sample)==403,"account without ECC");
        Check(await Report(owner,sample with{operation1=999})==400,"unknown operation");
        Check(await Report(owner,sample with{reason1=999})==400,"unknown reason");
        Check(await Report(owner,sample with{request0=0})==400,"missing request");
        Check(await Report(owner,sample with{page=-1})==400,"invalid page");
        Check(await Report(owner,sample with{failure0=300})==400,"wrong command source");
        Check(await Report(owner,sample with{failure1=sample.failure0,operation1=6,reason1=11,request1=2})==400,"duplicate report");
        var bad=JsonSerializer.Deserialize<Dictionary<string,object>>(JsonSerializer.Serialize(sample))!;
        bad["reason1"]="PRIVATE_CANARY";
        Check(await Report(owner,bad)==400,"no unvetted reason");
        Check(!DesktopTrace.Reports.Any(e=>e.Detail.Contains("PRIVATE_CANARY")||e.Detail.Contains("web-1888800012345")),"no partial or private report");
        var failures=DesktopTrace.BrowserReports;
        Check(failures.IsEmpty,"invalid envelopes cannot deliver partial reports");
        var sent=await Task.WhenAll(Enumerable.Range(0,8).Select(_=>Report(owner,sample)));
        Check(sent.All(status=>status==204)&&failures.Count==2,"concurrent retries accepted only once");
        Check(failures.Contains((sample.page,2,"stop","deliveryUnknown","execute","remote.js",5000))&&
            failures.Contains((sample.page,7,"save","TypeError","execute","unknown",5000)),"independent structured failures");
        Check(!DesktopTrace.Reports.Any(e=>e.Level=="ERROR"),"no second unstructured error");
        foreach(int size in new[]{1,3,4}){
            var rows=JsonSerializer.Deserialize<Dictionary<string,object>>(JsonSerializer.Serialize(sample))!;
            if(size==1)foreach(string column in new[]{"failure","operation","reason","request"})rows.Remove(column+"1");
            for(int i=2;i<size;i++){
                rows["failure"+i]=300+remote;rows["operation"+i]=5;
                rows["reason"+i]=12;rows["request"+i]=20+i;
            }
            Check(await Report(owner,rows)==204,"browser reports "+size);
        }
        Check(failures.Count==4,"mixed retries forward only new events");
        var single=new{sample.frames,sample.slow,sample.elapsed,sample.inputCount,sample.inputP95,
            sample.missed,sample.peak,sample.counts,sample.timingSession,sample.page,
            sample.failure0,sample.operation0,sample.reason0,sample.request0};
        Check(await Report(owner,single with{elapsed=6000})==204&&failures.Count==4,"later sample retains original event");
        Check(await Report(owner,single with{request0=3})==204&&failures.Count==5,"independent request");
        Check(await Report(owner,single with{reason0=12})==204&&failures.Count==6,"independent reason");
        Check(await Report(owner,single with{operation0=5})==204&&failures.Count==7,"independent action");
        Check(await Report(owner,single with{page=sample.page+1})==204&&failures.Count==8,"independent page");
        Check(await Report(owner,sample with{failure1=300+remote})==204&&failures.Count==9,"independent asset");
        using var other=Client(app,new());
        await Login(other,"local",false);
        using var peer=JsonDocument.Parse(await (await other.PostAsJsonAsync("/api/status",new{})).Content.ReadAsStringAsync());
        var peerKey=peer.RootElement.GetProperty("timingSession").GetInt64();
        Check(await Report(other,single with{timingSession=peerKey})==204&&failures.Count==10,"independent login");
        Check(actions==beforeReports,"timing never dispatched server actions");
        Console.WriteLine("PASS Phase A timing legacy 3/5/8/9 and detailed 14/18/22/26 fields, nine refusals, atomic validation, zero commands.");
        Console.WriteLine("PASS eight concurrent submissions delivered two structured failures once each. Mixed retries and independent login, page, request, action, reason and asset checks passed.");
    }
    Check((int)(await one.PostAsJsonAsync("/api/logout",new{})).StatusCode==204,"logout");
    Check((int)(await one.PostAsJsonAsync("/api/status",new{})).StatusCode==401,"signed out");
}
Console.WriteLine("PASS loopback HTTPS, two users, filtered snapshots, action scopes, revocation, one-use queue, origin, host, move, certificate and trusted return");
namespace Ecc.Desktop {
    static class DesktopTrace{
        internal static string[] FailureAssets=[],FailureStages=[];
        internal static readonly System.Collections.Concurrent.ConcurrentQueue<(long,int,string,string,string,string,int)> BrowserReports=new();
        internal static void BrowserFailure(long page,int request,string action,string reason,string stage,string asset,int elapsed)=>
            BrowserReports.Enqueue((page,request,action,reason,stage,asset,elapsed));
        internal static readonly System.Collections.Concurrent.ConcurrentQueue<(string Level,string Detail)> Reports=new();
        internal static readonly System.Collections.Concurrent.ConcurrentDictionary<string,bool> Categories=new();
        internal static void Log(string level,string area,string detail,double? ms=null){
            Reports.Enqueue((level,detail));
            if(detail.StartsWith("Browser device ")&&!detail.Contains("intervals"))
                foreach(var source in new[]{"Navigation","Performance","Browser"})
                    if(detail.Contains(" "+source+" "))Categories.TryAdd(source+level,true);
            if(level=="ERROR")Console.WriteLine(area+" "+detail);
        }
    }
}
