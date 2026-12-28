using Ecc.Desktop;
using System.Text.Json;
using static Ecc.Desktop.AgentDelegation;

var clock=new FakeClock();
var policy=new AgentDelegation(clock);
var owner=new Scope("DesktopOwner","local","PZ","Assistant",true,true);
var pin=new Pin(new string('A',64),123,10000);
string Key()=>Guid.NewGuid().ToString("N");
int count=0;
Decision Verify(Decision result,bool allowed,string status){
    if(result.Allowed!=allowed||result.Status!=status)throw new Exception($"Expected {allowed}/{status}, got {result}");
    count++;
    return result;
}
string Propose()=>Verify(policy.Propose(owner,pin,"Stop",Key()),true,"pending").Id;
Verify(policy.Read(owner),false,"disabled");
foreach(var role in new[]{"Observer","Assistant","Operator","Autonomous","Administrator"}){
    var s=owner with {Role=role};
    Verify(policy.Grant(s),true,"granted");
    Verify(policy.Read(s),true,"allowed");
    var proposal=policy.Propose(s,pin,"Stop",Key());
    if(role=="Observer")Verify(proposal,false,"denied");
    else{
        var id=Verify(proposal,true,"pending").Id;
        Verify(policy.Begin(s,pin,id),false,"approval-required");
        Verify(policy.Cancel(s,id),true,"cancelled");
        Verify(policy.Approve(s,pin,id),false,"unknown");
    }
}
clock.Advance(60);
foreach(var bad in new[]{owner with {Role="secret"},owner with {Agent="secret"},owner with {User="secret"},owner with {Profile="secret"},owner with {CanRead=false}})
    Verify(policy.Grant(bad),false,"denied");
Verify(policy.Grant(owner with {CanAct=false}),true,"granted");
Verify(policy.Propose(owner,pin,"Stop",Key()),false,"denied");
policy.Grant(owner);
Verify(policy.Read(owner with {Profile="HY"}),false,"denied");
Verify(policy.Read(owner with {Agent="hermes"}),false,"denied");
Verify(policy.Propose(owner,pin,"secret",Key()),false,"invalid");
Verify(policy.Propose(owner,pin,"Stop","secret"),false,"invalid");
Verify(policy.Propose(owner,pin with {Started=0},"Stop",Key()),false,"invalid");
var key=Key();
var current=Verify(policy.Propose(owner,pin,"Stop",key),true,"pending").Id;
Verify(policy.Propose(owner,pin,"Stop",key),false,"duplicate");
Verify(policy.Propose(owner,pin,"Stop",Key()),false,"conflict");
Verify(policy.Approve(owner,pin,current),true,"approved");
Verify(policy.Approve(owner,pin,current),false,"duplicate");
Verify(policy.Begin(owner with {CanAct=false},pin,current),false,"revoked");
Verify(policy.Begin(owner,pin,current),false,"disabled");
policy.Grant(owner);
foreach(var stale in new[]{pin with {Pid=124},pin with {Started=10001},pin with {Revision=new string('B',64)}}){
    current=Propose();
    Verify(policy.Approve(owner,pin,current),true,"approved");
    Verify(policy.Begin(owner,stale,current),false,"stale");
    Verify(policy.Begin(owner,pin,current),false,"unknown");
}
current=Propose();
Verify(policy.Approve(owner,pin with {Pid=999},current),false,"stale");
Verify(policy.Propose(owner,pin,"Stop",Key()),false,"rate-limited");
clock.Advance(60);
current=Propose();
clock.Advance(60);
Verify(policy.Approve(owner,pin,current),false,"expired");
current=Propose();
policy.Approve(owner,pin,current);
clock.Advance(30);
Verify(policy.Begin(owner,pin,current),false,"expired");
current=Propose();
policy.Approve(owner,pin,current);
policy.Revoke();
Verify(policy.Begin(owner,pin,current),false,"disabled");
policy.Grant(owner);
Verify(policy.Begin(owner,pin,current),false,"unknown");
current=Propose();
policy.Approve(owner,pin,current);
int winners=0;
Parallel.For(0,32,_=>{if(policy.Begin(owner,pin,current).Allowed)Interlocked.Increment(ref winners);});
if(winners!=1)throw new Exception("Dispatch race");
Verify(policy.Cancel(owner,current),false,"already-running");
Verify(policy.Revoke(),true,"already-running");
Verify(policy.Grant(owner),false,"busy");
Verify(policy.Finish(Key(),true),false,"unknown");
Verify(policy.Finish(current,false),false,"failed");
policy.Grant(owner);
clock.Advance(900);
Verify(policy.Read(owner),false,"expired");
policy=new AgentDelegation(clock);
for(int i=0;i<256;i++){
    if(i%5==0){clock.Advance(60); policy.Grant(owner);}
    current=Propose();
    policy.Cancel(owner,current);
}
Verify(policy.Propose(owner,pin,"Stop",Key()),false,"capacity");
long Now()=>clock.GetUtcNow().ToUnixTimeMilliseconds();
Roster Sample(int n,long offset=0)=>new(n,Now()+offset,Now()+offset+30000);
foreach(var role in new[]{"Observer","Assistant","Operator","Autonomous","Administrator"}){
    var actor=owner with {Role=role};
    policy=new AgentDelegation(clock);
    policy.Grant(actor);
    var permitted=role is "Operator" or "Autonomous" or "Administrator";
    Verify(policy.Query(actor,pin,null),permitted,permitted?"allowed":"denied");
    if(permitted){
        Verify(policy.Query(actor,pin,null),false,"rate-limited");
        Verify(policy.Observe(actor,pin,null,Sample(1)),true,"observed");
    }
    var watch=policy.Propose(actor,pin,"StopWhenEmpty",Key());
    if(role is not ("Operator" or "Autonomous")){
        Verify(watch,false,"denied");
        continue;
    }
    var id=Verify(watch,true,"waiting").Id;
    Verify(policy.Approve(actor,pin,id),false,"conditional-only");
    Verify(policy.Begin(actor,pin,id),false,"conditional-only");
    Verify(policy.Query(actor,pin,Key()),false,"unknown");
    Verify(policy.Query(actor,pin,null),false,"conflict");
    void Poll(Roster? sample,string expected){
        clock.Advance(3);
        Verify(policy.Query(actor,pin,id),true,"allowed");
        Verify(policy.Observe(actor,pin,id,sample),true,expected);
    }
    Poll(null,"waiting");
    Poll(Sample(2,-4000),"waiting");
    Poll(Sample(0),"waiting");
    Verify(policy.BeginEmpty(actor,pin,id,Sample(0)),false,"unconfirmed");
    Poll(Sample(2),"occupied-seen");
    var lastOccupied=Now()-3000;
    Poll(new(1,lastOccupied-2000,lastOccupied+28000),"occupied-seen");
    Poll(new(0,lastOccupied-1000,lastOccupied+29000),"occupied-seen");
    foreach(var invalid in new Roster?[]{null,Sample(-1),Sample(0,-15001),Sample(0,90000),
        new(0,Now(),Now()),new(0,Now(),Now()+30001)})Poll(invalid,"occupied-seen");
    var zero=Sample(0);
    Poll(zero,"empty");
    Verify(policy.BeginEmpty(actor,pin,id,Sample(0)),false,"unconfirmed");
    clock.Advance(13);
    Verify(policy.BeginEmpty(actor,pin,id,zero),false,"unconfirmed");
    zero=Sample(0);
    Poll(zero,"empty");
    Verify(policy.BeginEmpty(actor,pin,id,zero),true,"running");
    Verify(policy.BeginEmpty(actor,pin,id,zero),false,"unconfirmed");
    Verify(policy.Finish(id,true),true,"confirmed");
    clock.Advance(60);
    string Watch()=>Verify(policy.Propose(actor,pin,"StopWhenEmpty",Key()),true,"waiting").Id;
    id=Watch();
    Verify(policy.Query(actor,pin with {Pid=456},id),false,"stale");
    Verify(policy.Query(actor,pin,id),false,"unknown");
    id=Watch();
    Verify(policy.Query(actor,pin,id),true,"allowed");
    Verify(policy.Cancel(actor,id),true,"cancelled");
    Verify(policy.Observe(actor,pin,id,Sample(0)),false,"unknown");
    id=Watch();
    clock.Advance(300);
    Verify(policy.Query(actor,pin,id),false,"expired");
    id=Watch();
    policy.Revoke();
    Verify(policy.Query(actor,pin,id),false,"disabled");
    var limited=actor with {CanAct=false};
    policy.Grant(limited);
    Verify(policy.Propose(limited,pin,"StopWhenEmpty",Key()),false,"denied");
}
foreach(bool revoke in new[]{false,true}){
    ServerChannel? scoped=null;
    scoped=new ServerChannel(clock){AgentRecordingStatus=()=>{
        if(revoke)scoped!.DisableTools();else clock.Advance(901);
        return null;
    }};
    scoped.GrantTools("local","PZ","Observer",false);
    if(scoped.HasReview)throw new Exception("Prior review survived a new grant");
    try{
        await scoped.AgentTool("local","PZ","InspectActivity","",(_,_)=>throw new Exception("Unexpected provider request"));
        throw new Exception("Released history after scope changed");
    }catch(InvalidDataException){count++;}
    if(scoped.Stops!=0||scoped.Installs!=0)throw new Exception("Inspection mutated state");
}
{
    var inspect=new ServerChannel(clock);
    var folder=Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory,"Logs","Desktop","Recordings")).FullName;
    var lease=Path.Combine(folder,".ecc-recording.lock");
    File.WriteAllText(lease,"");
    var segment=Path.Combine(folder,"Performance-20250101-000000000-"+Guid.NewGuid().ToString("N")+".jsonl");
    File.WriteAllLines(segment,Enumerable.Range(0,12).Select(i=>JsonSerializer.Serialize(new Dictionary<string,object>{
        ["utc"]=DateTime.UnixEpoch.AddSeconds(i),["cpu"]=i,["ram"]=2,["profile.PZ.Valid"]=1,["profile.PZ.read"]=3.25,
        ["profile.PZ2.write"]=999,["journal.events"]="secret",["password"]="secret",["disk.C.read"]=997
    })));
    async Task<JsonElement> Inspect(string ticket="",bool deny=false){
        try{
            var page=JsonSerializer.SerializeToElement(await inspect.AgentTool("local","PZ","InspectRecording",ticket,
                (_,_)=>throw new Exception("Unexpected provider call")));
            if(deny||page.ToString().Contains("secret")||page.ToString().Contains("Performance-"))throw new Exception("Unsafe replay");
            count++;
            return page;
        }catch(InvalidDataException)when(deny){count++;return default;}
    }
    inspect.GrantTools("local","PZ","Observer",false);
    await Inspect(deny:true);
    try{inspect.GrantTools("local","PZ","Operator",true,allowRecording:true);throw new Exception("Action grant accepted");}
    catch(InvalidDataException){count++;}
    inspect.GrantTools("local","PZ","Observer",false,allowRecording:true);
    using(var held=File.Open(lease,FileMode.Open,FileAccess.ReadWrite,FileShare.None))await Inspect(deny:true);
    var firstPage=await Inspect();
    var frames=firstPage.GetProperty("frames");
    var firstFrame=frames[0];
    if(frames.GetArrayLength()!=10||firstFrame.EnumerateObject().Count()!=5||firstFrame.GetProperty("cpu").GetInt32()!=11||
        firstFrame.GetProperty("read").GetDouble()!=3.25||firstFrame.GetProperty("write").ValueKind!=JsonValueKind.Null)
        throw new Exception("Cross-profile recording or page limit");
    string cursor=firstPage.GetProperty("next").GetString()!;
    var lastPage=await Inspect(cursor);
    if(lastPage.GetProperty("frames").GetArrayLength()!=2||lastPage.GetProperty("next").ValueKind!=JsonValueKind.Null)
        throw new Exception("Recording page gap");
    await Inspect(cursor,true);
    cursor=(await Inspect()).GetProperty("next").GetString()!;
    File.AppendAllText(segment,"partial");
    await Inspect(cursor,true);
    await Inspect(deny:true);
    inspect.DisableTools();
    await Inspect(deny:true);
}
var channel=new ServerChannel(clock);
Verify(policy.Grant(owner with {Agent="chatgpt"}),true,"granted");
channel.GrantTools("local","PZ","Operator",true);
async Task<JsonElement> Run(string op,string request,string expected){
    clock.Advance(5);
    var reply=JsonSerializer.SerializeToElement(await channel.AgentTool("local","PZ",op,request,
        (_,_)=>throw new Exception("Unexpected provider request")));
    if(reply.GetProperty("status").GetString()!=expected)throw new Exception($"Unexpected {op} response {reply}");
    count++;
    return reply;
}
var activity=(await Run("InspectActivity","","observed")).GetProperty("activity");
if(!activity.GetProperty("manual").GetBoolean()||activity.GetProperty("editing").GetBoolean())throw new Exception("Activity scope");
foreach(var (profile,page) in new[]{("HY",1),("PZ",53)}){
    try{
        await channel.AgentTool("local",profile,"InspectActivity","",(_,_)=>throw new Exception("Unexpected provider request"),page);
        throw new Exception("Invalid activity accepted");
    }catch(InvalidDataException){count++;}
}
var refresh=await Run("RefreshPlayers","","observed");
if(refresh.GetProperty("players").GetInt32()!=1)throw new Exception("Roster count");
var watchId=(await Run("StopWhenEmpty",Key(),"waiting")).GetProperty("id").GetString()!;
channel.Players=0;
await Run("CheckStop",watchId,"waiting");
channel.Players=1;
if(!(await Run("CheckStop",watchId,"waiting")).GetProperty("seenPlayers").GetBoolean())throw new Exception("Positive observation");
channel.Players=0;
channel.Pending=true;
await Run("CheckStop",watchId,"waiting");
channel.Pending=false;
channel.Trusted=false;
await Run("CheckStop",watchId,"waiting");
channel.Trusted=true;
if(channel.Stops!=0)throw new Exception("Premature stop");
await Run("CheckStop",watchId,"confirmed");
if(channel.Stops!=1)throw new Exception("Expected one graceful stop");
// Exercise the dispatcher as well as the policy. The worker and provider are local fixtures.
async Task Reject(Func<Task<object>> request){
    try{await request();throw new Exception("Unexpected delegated authorization");}
    catch(InvalidDataException){count++;}
}
Task<string> NoPrompt(string text,CancellationToken token)=>throw new Exception("Unexpected provider request");
Task<string> Reply(string prompt,string response){
    if(prompt.Contains("secret")||prompt.Contains(pin.Revision))throw new Exception("Untrusted data reached provider");
    return Task.FromResult(response);
}
string Receipt(object result,string expected){
    var data=JsonSerializer.SerializeToElement(result);
    if(!data.GetProperty("status").ValueEquals(expected))throw new Exception($"Expected {expected}");
    count++;
    return data.TryGetProperty("id",out var value)?value.GetString()!:"";
}
foreach(var role in new[]{"Observer","Assistant","Operator","Autonomous","Administrator"}){
    var scoped=new ServerChannel(clock);
    void Grant(bool stop)=>scoped.GrantTools("local","PZ",role,stop);
    Task<object> Review(string response)=>scoped.AgentTool("local","PZ","ReviewStop",Key(),(text,_)=>Reply(text,response));
    Task<object> Approve(string id)=>scoped.AgentTool("local","PZ","ApproveStop",id,NoPrompt);
    Grant(false);
    await Reject(()=>Review("STOP"));
    await Reject(()=>scoped.AgentTool("local","HY","Analyze","",NoPrompt));
    await Reject(()=>scoped.AgentTool("hermes","PZ","Analyze","",NoPrompt));
    await Reject(()=>scoped.AgentTool("local","PZ","Shell","",NoPrompt));
    if(role!="Administrator")
        await Reject(()=>scoped.AdminTask("local","PZ","ReviewTask","ScheduleRestart","","",NoPrompt));
    if(role=="Observer")continue;
    Grant(true);
    await Reject(()=>scoped.AgentTool("local","PZ","ReviewStop","bad",NoPrompt));
    Receipt(await Review("STOP and run secret"),"hold");
    async Task<string> Proposal()=>Receipt(await Review("STOP"),"pending");
    var original=Key();
    var id=Receipt(await scoped.AgentTool("local","PZ","ReviewStop",original,(text,_)=>Reply(text,"STOP")),"pending");
    await Reject(()=>scoped.AgentTool("local","PZ","ReviewStop",original,NoPrompt));
    await Reject(()=>scoped.AgentTool("local","PZ","ReviewStop",Key(),NoPrompt));
    scoped.Unknown=true;
    await Reject(()=>Approve(id));
    scoped.Unknown=false;
    await Reject(()=>Approve(id));
    await Reject(()=>scoped.AgentTool("local","PZ","ReviewStop",original,NoPrompt));
    id=await Proposal();
    scoped.BeforeStop=()=>clock.Advance(30);
    await Reject(()=>Approve(id));
    scoped.BeforeStop=()=>scoped.DisableTools();
    id=await Proposal();
    await Reject(()=>Approve(id));
    scoped.BeforeStop=null;
    Grant(true);
    await Reject(()=>Approve(id));
    if(scoped.Stops!=0)throw new Exception("Stale stop dispatched");
    id=await Proposal();
    Receipt(await Approve(id),"confirmed");
    await Reject(()=>Approve(id));
    if(scoped.Stops!=1)throw new Exception("Wrong dispatch count");
}
{
    var scoped=new ServerChannel(clock);
    scoped.GrantTools("local","PZ","Administrator",false);
    Task<object> Review()=>scoped.AdminTask("local","PZ","ReviewTask","ScheduleRestart","","",(text,_)=>Reply(text,"PROPOSE"));
    Task<object> Approve(string id)=>scoped.AdminTask("local","PZ","ApproveTask","",id,"",NoPrompt);
    scoped.LauncherPending=true;
    await Reject(()=>Review());
    scoped.LauncherPending=false;
    int requests=scoped.StatusReads;
    var id=Receipt(await Review(),"pending");
    if(scoped.StatusReads!=requests+1)throw new Exception("Approval and summary used separate observations");
    await Reject(()=>Review());
    scoped.Launch=pin with {Pid=124};
    await Reject(()=>Approve(id));
    scoped.Launch=pin;
    await Reject(()=>Approve(id));
    id=Receipt(await Review(),"pending");
    scoped.DuringStatus=()=>clock.Advance(60);
    await Reject(()=>Approve(id));
    scoped.DuringStatus=null;
    await Reject(()=>Approve(id));
    id=Receipt(await Review(),"pending");
    scoped.Launch=pin with {Revision=new string('B',64)};
    await Reject(()=>Approve(id));
    scoped.Launch=pin;
    scoped.GrantTools("local","PZ","Administrator",false);
    clock.Advance(890);
    id=Receipt(await Review(),"pending");
    var receipt=JsonSerializer.SerializeToElement(await Approve(id));
    Receipt(receipt,"authorized");
    if(receipt.GetProperty("pid").GetInt32()!=pin.Pid||receipt.GetProperty("started").GetInt64()!=pin.Started||
        receipt.GetProperty("expires").GetInt64()!=Now()+10000||scoped.ApprovalReads!=4)
        throw new Exception("Review lost process identity, grant deadline or worker revision check");
    await Reject(()=>Approve(id));
}
{
    var scoped=new ServerChannel(clock){Stops=1};
    foreach(var invalid in new Action[]{
        ()=>scoped.GrantTools("local","PZ","Observer",true),
        ()=>scoped.GrantTools("local","PZ","Assistant",false,allowUpdate:true),
        ()=>scoped.GrantTools("local","HY","Administrator",true,allowUpdate:true),
        ()=>scoped.GrantTools("local","HY","Administrator",false,allowUpdate:true,allowFiles:true)
    }){
        try{invalid();throw new Exception("Accepted contradictory permissions");}
        catch(InvalidDataException){count++;}
    }
    scoped.GrantTools("local","HY","Administrator",false,allowUpdate:true);
    await Reject(()=>scoped.AgentTool("local","HY","Inspect","",NoPrompt));
    await Reject(()=>scoped.AgentTool("local","HY","RefreshPlayers","",NoPrompt));
    if(scoped.StatusReads!=0)throw new Exception("Update grant exposed online tools");
}
async Task<string> Update(string op,string id,string expected){
    try{
        var result=JsonSerializer.SerializeToElement(await channel.AgentUpdate("local","HY",op,id,op=="PreviewUpdate"?pin.Revision:""));
        if(result.GetProperty("status").GetString()!=expected)throw new Exception($"Unexpected {op} result {result}");
        count++;
        return result.TryGetProperty("id",out var ticket)?ticket.GetString()!:"";
    }catch(InvalidDataException)when(expected=="denied"){count++;return "";}
}
await Update("PreviewUpdate",Key(),"denied");
void Admin()=>channel.GrantTools("local","HY","Administrator",false,true);
Admin();
var request=Key();
var ticket=await Update("PreviewUpdate",request,"pending");
await Update("ApproveUpdate",Key(),"denied");
await Update("CancelUpdate",ticket,"cancelled");
await Update("ApproveUpdate",ticket,"denied");
await Update("PreviewUpdate",request,"denied");
ticket=await Update("PreviewUpdate",Key(),"pending");
clock.Advance(60);
await Update("ApproveUpdate",ticket,"denied");
ticket=await Update("PreviewUpdate",Key(),"pending");
channel.DisableTools();
Admin();
await Update("ApproveUpdate",ticket,"denied");
ticket=await Update("PreviewUpdate",Key(),"pending");
channel.FailPreflight=true;
await Update("ApproveUpdate",ticket,"denied");
channel.FailPreflight=false;
await Update("ApproveUpdate",ticket,"denied");
if(channel.Installs!=0)throw new Exception("Premature install");
ticket=await Update("PreviewUpdate",Key(),"pending");
channel.FailInstall=true;
await Update("ApproveUpdate",ticket,"denied");
channel.FailInstall=false;
await Update("ApproveUpdate",ticket,"denied");
ticket=await Update("PreviewUpdate",Key(),"pending");
await Update("ApproveUpdate",ticket,"confirmed");
await Update("ApproveUpdate",ticket,"denied");
if(channel.Installs!=2)throw new Exception("Unexpected retry count");
clock.Advance(60);
ticket=await Update("PreviewUpdate",Key(),"pending");
channel.DuringPreflight=()=>channel.DisableTools();
await Update("ApproveUpdate",ticket,"denied");
channel.DuringPreflight=null;
Admin();
if(channel.Installs!=2)throw new Exception("Revoked update dispatched");
ticket=await Update("PreviewUpdate",Key(),"pending");
channel.DuringInstall=()=>Update("CancelUpdate",ticket,"cancelling").GetAwaiter().GetResult();
await Update("ApproveUpdate",ticket,"denied");
if(!channel.CancellationObserved)throw new Exception("Cancellation did not reach installer");
foreach(var (game,action) in new[]{("Minecraft","Flight"),("Minecraft","Nether"),("Hytale","HytaleMod"),("SPT","SptMod"),("ProjectZomboid","Mod")}){
    var files=new ServerChannel(clock){Stops=1,ExpectedGame=game};
    files.GrantTools("local","OFF","Administrator",false,allowFiles:true);
    var destination=Guid.NewGuid().ToString();
    async Task<string> Request(string op,string kind,string id,string expected){
        try{
            var result=JsonSerializer.SerializeToElement(await files.AdminTask("local","OFF",op,kind,id,destination,(text,ct)=>{
                if(!text.Contains(game)||text.Contains(destination)||text.Contains(pin.Revision))throw new Exception("Unexpected offline prompt");
                return Task.FromResult("PROPOSE");
            },pin.Revision));
            if(!result.GetProperty("status").ValueEquals(expected))throw new Exception("Unexpected offline decision");
            if(expected=="authorized"&&(!result.GetProperty("destination").ValueEquals(destination)||!result.GetProperty("id").ValueEquals(id)||
                result.GetProperty("expires").GetInt64()!=Now()+60000||result.GetProperty("pid").GetInt32()!=0||
                result.GetProperty("started").GetInt64()!=0))throw new Exception("Changed offline target or approval deadline");
            count++;
            return result.TryGetProperty("id",out var value)?value.GetString()!:"";
        }catch(InvalidDataException)when(expected=="denied"){count++;return "";}
    }
    await Request("ReviewTask","WriteFile","","denied");
    var review=await Request("ReviewTask","Enable"+action,"","pending");
    await Request("ApproveTask","",review,"authorized");
    await Request("ApproveTask","",review,"denied");
    review=await Request("ReviewTask","Disable"+action,"","pending");
    await Request("DismissTask","",review,"cancelled");
    await Request("ApproveTask","",review,"denied");
    review=await Request("ReviewTask","Enable"+action,"","pending");
    files.Stops=0;
    await Request("ApproveTask","",review,"denied");
    files.Stops=1;
    await Request("ApproveTask","",review,"denied");
    review=await Request("ReviewTask","Disable"+action,"","pending");
    clock.Advance(901);
    await Request("ApproveTask","",review,"denied");
}
if(DesktopTrace.Secret||!DesktopTrace.Levels.SetEquals(["DEBUG","CONTEXT","ERROR","PERF"]))throw new Exception("Trace contract");
Console.WriteLine($"PASS {count} policy assertions, single concurrent dispatch and trace contract");
sealed class FakeClock:TimeProvider
{
    long stamp;
    public override long TimestampFrequency=>1;
    public override long GetTimestamp()=>stamp;
    public override DateTimeOffset GetUtcNow()=>DateTimeOffset.UnixEpoch.AddSeconds(stamp);
    internal void Advance(int seconds)=>stamp+=seconds;
}
namespace Ecc.Desktop
{
    // In-memory worker transport. Exercise the actual host dispatcher without
    // opening the desktop, invoking a provider or starting a game.
    internal sealed partial class ServerChannel
    {
        private readonly TimeProvider clock;
        internal ServerChannel(TimeProvider time){clock=updateClock=time;delegation=new(time);}
        internal bool FailPreflight,FailInstall;
        internal Action? DuringPreflight,DuringInstall,DuringStatus,BeforeStop;
        internal bool CancellationObserved;
        internal int Installs;
        private enum MaintenanceReadiness{Ready}
        private MaintenanceReadiness CheckMaintenanceAccess()=>MaintenanceReadiness.Ready;
        private sealed record MaintenanceStep(string Prefix,string Revision,string Kind,int Minutes,bool Discord,bool Players,bool Update,bool Backup,int Pid,long Started);
        private bool restoringConfig=false;
        private Task<string?> MaintenanceHytale(MaintenanceStep step,bool install,string area,CancellationToken token,string? downloaderReview=null){
            if(downloaderReview!=(install?new string('B',64):""))throw new Exception("Unpinned downloader");
            token.ThrowIfCancellationRequested();
            if(step.Prefix!="HY"||step.Revision!=new string('A',64)||!step.Update||step.Kind!="Update")
                throw new Exception("Unpinned update");
            if(install){
                Installs++;
                DuringInstall?.Invoke();
                CancellationObserved=token.IsCancellationRequested;
                token.ThrowIfCancellationRequested();
                if(FailInstall)throw new InvalidOperationException("secret");
            }
            return Task.FromResult<string?>(new string('B',64));
        }
        private const bool Exiting=false,PausedForRecovery=false,UpdateClosing=false,LostWorker=false,
            planningClosed=false,MaintenanceHeld=false,Working=false;
        private readonly string[] running=["PZ"],recoveryKeys=[];
        private readonly Dictionary<string,(string Prefix,EventWaitHandle Ready)> stagedUpdates=[];
        private readonly HashSet<string> manualTargets=["PZ"],updating=["HY"];
        internal string ExpectedGame="Hytale";
        internal sealed record MaintenanceTarget(string Prefix,string Revision,int Pid,long Started);
        internal bool HasReview=>taskReview!=null;
        private readonly CancellationToken shutdown=default;
        private readonly string dataRoot=AppContext.BaseDirectory;
        private int pending;
        internal int Players=1,Stops,StatusReads,ApprovalReads;
        internal bool Pending,Trusted=true,Unknown,LauncherPending;
        internal Pin Launch=new(new string('A',64),123,10000);
        private bool InUse(string prefix)=>Stops==0;
        private static MaintenanceTarget MaintenanceIdentity(JsonElement row)=>new(row.GetProperty("prefix").GetString()!,
            row.GetProperty("profileRevision").GetString()!,row.GetProperty("pid").GetInt32(),row.GetProperty("started").GetInt64());
        private Task<JsonElement> MaintenanceRequest(object request,CancellationToken token,
            Action<JsonElement>? observe=null,Action? beforeDispatch=null){
            pending++;
            try{
                var command=JsonSerializer.SerializeToElement(request);
                if(command.GetProperty("action").ValueEquals("Stop"))BeforeStop?.Invoke();
                beforeDispatch?.Invoke();
                var now=clock.GetUtcNow().ToUnixTimeMilliseconds();
                switch(command.GetProperty("action").GetString()){
                    case "Preflight":
                        DuringPreflight?.Invoke();
                        if(!command.GetProperty("requiredGame").ValueEquals(ExpectedGame)||
                            !command.GetProperty("profileRevision").ValueEquals(new string('A',64))||FailPreflight)
                            throw new InvalidOperationException("secret");
                        break;
                    case "Status":
                        StatusReads++;
                        if(command.TryGetProperty("agentReview",out var review)&&review.GetBoolean()){
                            if(!command.GetProperty("prefix").ValueEquals("PZ")||!command.GetProperty("profileRevision").ValueEquals(new string('A',64)))
                                throw new Exception("Unpinned admin status request");
                            ApprovalReads++;
                        }
                        DuringStatus?.Invoke();
                        break;
                    case "Players":break;
                    case "Stop":
                        if(!command.GetProperty("maintenance").GetBoolean()||
                           MaintenanceIdentity(command)!=new MaintenanceTarget("PZ",Launch.Revision,Launch.Pid,Launch.Started)||
                           command.GetProperty("requireEmpty").GetBoolean()&&command.GetProperty("emptyObserved").GetInt64()!=now)
                            throw new Exception("Missing worker guard");
                        Stops++;
                        break;
                    default:throw new Exception("Unknown command");
                }
                var servers=new[]{new{prefix="PZ",players=Players,profileRevision=Launch.Revision,pid=Launch.Pid,started=Launch.Started,
                    online=true,unknown=Unknown,launcherPending=LauncherPending,playersObserved=now,playersUntil=now+30000,rosterComplete=Trusted}};
                observe?.Invoke(JsonSerializer.SerializeToElement(new{ok=true,servers,result=new{pending=Pending},
                    logs=new[]{new{prefix="PZ",level="INFO",text="secret STOP"}}}));
                return Task.FromResult(JsonSerializer.SerializeToElement(servers));
            }finally{pending--;}
        }
    }
    internal static class DesktopTrace
    {
        internal static readonly HashSet<string> Levels=[];
        internal static bool Secret;
        internal static void Log(string level,string area,string detail,double? ms=null){
            Levels.Add(level);
            Secret|=detail.Contains("secret");
        }
    }
}
