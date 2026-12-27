using System.Diagnostics;
using System.IO.Pipes;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

// Keep ServerManager's process handles and console streams in the same runspace
// across WebView reloads. There is deliberately no HTTP server-control route.
internal sealed partial class ServerChannel(string root, string dataRoot, CancellationToken shutdown,HttpMessageHandler? aiTestHandler=null) : IDisposable
{
    internal LanTickets? BrowserTickets {get;init;}
    private Process? worker;
    private StreamReader? replies;
    private bool? treeFailed;
    private int lastTreeRoots=-1;
    private long lastTreeLog;
    private void TraceTree(JsonElement sample)
    {
        var failed=sample.GetProperty("failed").GetBoolean();
        var roots=sample.TryGetProperty("roots",out var count)?count.GetInt32():0;
        var changed=treeFailed!=failed||lastTreeRoots!=roots;
        if(changed){
            DesktopTrace.Log("DEBUG","Performance",$"Background collector has {roots} active profile groups.");
            DesktopTrace.Log(failed?"ERROR":"CONTEXT","Performance",failed?
                "Process discovery or disk collection is unavailable. Check sensor health in Performance.":
                "Process, memory and disk sampling is active. Missing measurements remain blank.");
            treeFailed=failed;
            lastTreeRoots=roots;
        }
        if(sample.TryGetProperty("elapsed",out var duration) &&
            (changed||duration.GetDouble()>1000||Environment.TickCount64-lastTreeLog>=30000)){
            lastTreeLog=Environment.TickCount64;
            DesktopTrace.Log("PERF","Performance","Background process tree and disk sample",duration.GetDouble());
        }
    }
    private readonly string nonce = Guid.NewGuid().ToString("N");
    private EventWaitHandle? detachSignal;
    private bool detached;
    internal bool CanLeaveServers=>!MaintenanceBusy&&updating.Count==0;
    internal void LeaveServers(){
        if(!CanLeaveServers)throw new InvalidOperationException("Wait for maintenance or the active profile change before detaching.");
        Exiting=true;
        PausedForRecovery=true;
        detachSignal?.Set();
        detached=true;
        DesktopTrace.Log("CONTEXT","Shutdown","Operator chose exit without stopping servers. No additional stop requested. Recovery required at next startup.");
    }
    private readonly SemaphoreSlim gate = new(1);
    private int pending, delayed;
    private readonly HashSet<string> manualTargets = new(StringComparer.OrdinalIgnoreCase);
    private bool DispatchBusy => pending>Volatile.Read(ref delayed)||updating.Count!=0;
    private bool active;
    private int page;
    private volatile bool failed;
    private DiscordChannel? discord;

    internal bool PausedForRecovery, Exiting;
    internal bool Working => MaintenanceBusy || pending!=0 || updating.Count!=0;
    internal bool LostWorker => failed || worker is {HasExited:true};
    private volatile string[] recoveryKeys=[];
    private bool InUse(string prefix)=>running.Contains(prefix)||recoveryKeys.Contains(prefix,StringComparer.OrdinalIgnoreCase);
    internal bool BeginProfileChange(string prefix) =>
        !MaintenanceBusy && !failed && pending==0 && !InUse(prefix) && !Exiting && updating.Add(prefix);
    internal void EndProfileChange(string prefix) => updating.Remove(prefix);
    internal async Task<string> ChangeIdentity(string key,string? next,string action,int requestId,Func<Task<string>> execute){
        if(next!=null && (InUse(next)||!updating.Add(next)))
            return JsonSerializer.Serialize(new{requestId,ok=false,error="The destination profile is busy."});
        try{
            if(discord==null)throw new InvalidOperationException();
            return await discord.ChangeIdentity(key,next,action,requestId,execute);
        }finally{if(next!=null)updating.Remove(next);}
    }
    public bool Busy => Working || (active && worker is { HasExited:false });

    public void Attach(CoreWebView2 core, Uri home)
    {
        _=WatchSchedules(core,home);
        _=WatchServers(core,home);
        discord=new DiscordChannel(dataRoot,dataRoot,shutdown,RunDiscordCommand,aiTestHandler);
        discord.Attach(core,home);
        AttachPlanning(core,home);
        core.NavigationStarting += (_,_)=>page++;
        core.WebMessageReceived += async (_, e) =>
        {
            if(UpdateClosing)return;
            if (shutdown.IsCancellationRequested || !Uri.TryCreate(e.Source,UriKind.Absolute,out var source) ||
                source.GetLeftPart(UriPartial.Path)!=home.GetLeftPart(UriPartial.Path)) return;
            var generation=page;
            try
            {
                string json=e.WebMessageAsJson;
                if (json.Length>65536) return;
                using var doc=JsonDocument.Parse(json);
                var body=doc.RootElement;
                var type=body.GetProperty("type").GetString()!;
                if(type=="server.planning"){await HandlePlanning(core,home,body,generation);return;}
                if(type=="server.operations"){await HandleSchedule(core,home,body,generation);return;}
                if(type.StartsWith("tools.",StringComparison.Ordinal)){await HandleTool(core,body,generation,e.AdditionalObjects);return;}
                await DispatchManual(type,body,generation,core.PostWebMessageAsJson);
            }
            catch(Exception) {return;}
        };
    }

    // Runs on the WebView UI context. Keep reservations there across asynchronous gate waits.
    private async Task DispatchManual(string type,JsonElement body,int generation,Action<string> post)
    {
            int id=0;
            bool changing=false;
            string? reserved=null;
            var timer=Stopwatch.StartNew();
            string area="Server Control";
            string response;
            try
            {
                string? action=type switch {
                    "server.cancelrecovery"=>"CancelRecovery","server.players"=>"Players","server.fika"=>"Fika",
                    "server.start"=>"Start", "server.stop"=>"Stop", "server.restart"=>"Restart",
                    "server.priority"=>"Priority", "server.preflight"=>"Preflight",
                    "server.status"=>"Status", "server.send"=>"Send", "server.transport"=>"Transport", _=>null
                };
                if (action==null) return;
                if((Exiting || PausedForRecovery) && action is "Start" or "Restart" or "Priority"){
                    post(JsonSerializer.Serialize(new{ok=false,requestId=body.GetProperty("requestId").GetInt32(),error="Finish recovery or shutdown before launching a server."}));
                    return;
                }
                id=body.GetProperty("requestId").GetInt32();
                if(MaintenanceBusy && !Exiting && action!="Status"){
                    post(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Wait for maintenance to finish or cancel it in Operations."}));
                    return;
                }
                changing=action!="Status";
                if (changing) pending++;
                var payload=body.GetProperty("profile");
                JsonElement? Field(string key)=>payload.TryGetProperty(key,out var v)?v:null;
                if(action is "Start" or "Restart" or "Preflight" && updating.Contains(Field("prefix")?.GetString()??"")){
                    post(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Wait until the game tool finishes updating the profile."}));
                    return;
                }
                var operation=action=="Send"?(Field("mode")?.GetString()=="chat"?"Live Logs · Chat":"Live Logs · Command"):"Server Control · "+action;
                area=DesktopTrace.Context(operation,id,payload);
                if(action is "Start" or "Restart" or "Stop" or "Preflight"){
                    var key=Field("prefix")?.GetString();
                    var reason=string.IsNullOrWhiteSpace(key)?"Select a saved profile.":
                        // The reviewed shutdown sequence marks Exiting before it stops owned PIDs.
                        action!="Stop" && (Exiting||PausedForRecovery)?"Server control is closing or recovering.":
                        failed?"Server control is unavailable. Check server status.":
                        manualTargets.Contains(key)?"An operation is already pending for this server.":
                        manualTargets.Count>=32?"Server queue is full. Wait for an operation to finish.":null;
                    if(reason!=null){
                        DesktopTrace.Log("WARN",area,reason);
                        post(JsonSerializer.Serialize(new {requestId=id,ok=false,serverLost=LostWorker,error=reason}));
                        return;
                    }
                    manualTargets.Add(key!);
                    reserved=key;
                }
                if(changing)DesktopTrace.Log("DEBUG",area,"Queued for the server worker. Process ownership will be checked before delivery.");
                var line=JsonSerializer.Serialize(new {action,prefix=Field("prefix"),profileRevision=Field("profileRevision"),
                    pid=Field("pid"),started=Field("started"),mode=Field("mode"),text=Field("text"),op=Field("op"),
                    verbose=(action is "Transport" or "Send") && Field("verbose")?.ValueKind==JsonValueKind.True,
                    protocol=action=="Transport"?Field("protocol"):null,route=action=="Send"?Field("route"):null});
                await gate.WaitAsync(shutdown);
                try
                {
                    if (generation!=page || shutdown.IsCancellationRequested) return;
                    if((reserved!=null||action=="Priority") && action!="Stop" && (Exiting||PausedForRecovery)){
                        post(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Server control began closing or recovering before dispatch."}));
                        return;
                    }
                    string? actor=null;
                    if(payload.TryGetProperty("lanTicket",out var ticket)){
                        actor=BrowserTickets?.Check(ticket.GetString()??"",action,reserved??"");
                        if(actor==null){
                            post(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Browser authorization expired or was revoked. Sign in and check the server."}));
                            return;
                        }
                        DesktopTrace.Log("DEBUG",area,$"Authorized {actor} at worker dispatch.");
                    }
                    if (failed || worker is {HasExited:true}) throw new IOException();
                    if (worker==null && !changing)
                        response=JsonSerializer.Serialize(new { requestId=id, ok=true, servers=Array.Empty<object>() });
                    else
                    {
                        var waited=timer.ElapsedMilliseconds;
                        var delivered=await Task.Run(async ()=>{
                            using var reply=await Exchange(line);
                            var result=reply.RootElement;
                            if(result.TryGetProperty("treeSample",out var tree))TraceTree(tree);
                            if(result.TryGetProperty("historyWarning",out var warning))
                                DesktopTrace.Log("ERROR","Operations",warning.GetString()!);
                            bool ok=result.GetProperty("ok").GetBoolean();
                            JsonElement? servers=result.TryGetProperty("servers",out var rows) && rows.ValueKind==JsonValueKind.Array ? rows : null;
                            var online=servers.HasValue?rows.EnumerateArray().Select(row=>row.GetProperty("prefix").GetString()!).ToArray():null;
                            JsonElement? logs=result.TryGetProperty("logs",out var entries) && entries.ValueKind==JsonValueKind.Array ? entries : null;
                            if(logs.HasValue){
                                foreach(var row in entries.EnumerateArray()){
                                    if(row.ValueKind!=JsonValueKind.Object||!row.TryGetProperty("logEvent",out var tag))continue;
                                    // Event codes are generated by the bridge. Game text never enters the journal.
                                    switch(tag.GetString()){
                                        case "loading": DesktopTrace.Log("DEBUG",area,"Loading bounded game history.");break;
                                        case "resumed": DesktopTrace.Log("CONTEXT",area,"Live log capture resumed.");break;
                                        case "failed": DesktopTrace.Log("ERROR",area,"A game log batch failed to parse.");break;
                                        case "reset": DesktopTrace.Log("CONTEXT",area,"Discarded log batch after source rotation.");break;
                                        case "missing": DesktopTrace.Log("CONTEXT",area,"Waiting for a game log source.");break;
                                    }
                                }
                            }
                            JsonElement? delivery=result.TryGetProperty("result",out var sent) ? sent : null;
                            var jsonReply=JsonSerializer.Serialize(new {requestId=id,ok,servers,logs,recoveries=result.GetProperty("recoveries"),result=delivery,error=ok?null:result.GetProperty("error").GetString()});
                            DesktopTrace.Server(area,action,result,waited,timer,logs?.GetArrayLength()??0);
                            if(actor!=null)DesktopTrace.Log(ok?"CONTEXT":"ERROR",area,$"Browser request by {actor} {(ok?"completed":"failed")}.");
                            return (jsonReply,online,events:result.TryGetProperty("discordEvents",out var ev)?ev.Clone():default);
                        },shutdown);
                        response=delivered.jsonReply;
                        discord?.RouteEvents(delivered.events);
                        if(delivered.online!=null){
                            running.Clear();
                            running.UnionWith(delivered.online);
                            active=running.Count!=0;
                        }else if(changing)active=true;
                    }
                }
                finally { gate.Release(); }
            }
            catch(Exception ex) when (!shutdown.IsCancellationRequested)
            {
                if(id==0)return;
                DesktopTrace.Log("ERROR",area,"Worker communication failed ("+ex.GetType().Name+"). Inspect the process before retrying.",timer.Elapsed.TotalMilliseconds);
                response=JsonSerializer.Serialize(new {requestId=id,ok=false,serverLost=LostWorker,error="Server control unavailable. Check the server process before retrying. Restart ECC if the worker exited."});
            }
            catch(Exception) {return;}
            finally {
                if(reserved!=null)manualTargets.Remove(reserved);
                if(changing)pending--;
            }
            if(generation==page && !shutdown.IsCancellationRequested)post(response);

    }

    private async Task<JsonDocument> Exchange(string line,Action<string>? progress=null,string? syncId=null)
    {
        try
        {
            if(failed)throw new IOException();
            if (worker==null)
            {
                var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"))
                {
                    UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=dataRoot,
                    RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true,
                    StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8
                };
                info.Environment.Remove("PSModulePath");
                info.Environment["ECC_SERVER_NONCE"]=nonce;
                info.Environment["ECC_SHUTDOWN_PUMP"]="1";
                var signalName="Local\\ECC-Detach-"+nonce;
                detachSignal??=new EventWaitHandle(false,EventResetMode.ManualReset,signalName);
                info.Environment["ECC_DETACH_EVENT"]=signalName;
                var name="ecc-server-"+Guid.NewGuid().ToString("N");
                var pipe=new NamedPipeServerStream(name,PipeDirection.In,1,PipeTransmissionMode.Byte,
                    PipeOptions.Asynchronous|PipeOptions.CurrentUserOnly);
                replies=new StreamReader(pipe,Encoding.UTF8);
                info.Environment["ECC_SERVER_PIPE"]=name;
                foreach(string arg in new[]{"-NoLogo","-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",
                    Path.Combine(root,"Desktop","ServerBridge.ps1"),"-Root",dataRoot}) info.ArgumentList.Add(arg);
                worker=Process.Start(info)??throw new IOException();
                _=worker.StandardOutput.BaseStream.CopyToAsync(Stream.Null);
                _=worker.StandardError.BaseStream.CopyToAsync(Stream.Null);
                using var startup=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
                startup.CancelAfter(TimeSpan.FromSeconds(15));
                await pipe.WaitForConnectionAsync(startup.Token);
            }
            using var deadline=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            deadline.CancelAfter(syncId!=null?TimeSpan.FromSeconds(20):
                line.StartsWith("{\"action\":\"Status\"",StringComparison.Ordinal)?TimeSpan.FromSeconds(60):TimeSpan.FromMinutes(10));
            await worker.StandardInput.WriteLineAsync(line.AsMemory(),deadline.Token);
            var marker="ECC:"+nonce+":";
            while(await replies!.ReadLineAsync(deadline.Token) is string output)
            {
                // The worker still owns the original stop. While its timer runs,
                // another request may use the pipe, with exactly one reader at a time.
                if(output.StartsWith("WAIT-"+marker,StringComparison.Ordinal)){
                    var ticket=output[(5+marker.Length)..];
                    if(!Guid.TryParseExact(ticket,"N",out _))throw new InvalidDataException();
                    // Save and exit have separate bounded timers. A live wait is not a dead pipe.
                    deadline.CancelAfter(TimeSpan.FromMinutes(10));
                    gate.Release();
                    try{await Task.Delay(200,shutdown);}
                    finally{await gate.WaitAsync();}
                    if(failed)throw new IOException();
                    await worker.StandardInput.WriteLineAsync(("CONTINUE-"+ticket).AsMemory(),deadline.Token);
                    continue;
                }
                if(output.StartsWith(marker,StringComparison.Ordinal)){
                    JsonDocument doc;
                    try{
                        doc=JsonDocument.Parse(output.AsMemory(marker.Length));
                        var body=doc.RootElement;
                        if(body.ValueKind!=JsonValueKind.Object ||
                            !body.TryGetProperty("ok",out var ok) || ok.ValueKind is not (JsonValueKind.True or JsonValueKind.False) ||
                            !body.TryGetProperty("logs",out var logs) || logs.ValueKind!=JsonValueKind.Array ||
                            !body.TryGetProperty("recoveries",out var pendingRows) || pendingRows.ValueKind!=JsonValueKind.Array ||
                            (body.TryGetProperty("servers",out var rows)?rows.ValueKind!=JsonValueKind.Array:ok.GetBoolean())){
                            doc.Dispose();
                            throw new JsonException();
                        }
                    }
                    catch(JsonException ex){
                        if(syncId!=null)continue;
                        // A complete frame was consumed. The command may already have
                        // run, so only ask the same owner for a fresh snapshot.
                        DesktopTrace.Log("ERROR","Server Control",$"Invalid worker reply ({output.Length} characters, byte {ex.BytePositionInLine}). Checking ownership without repeating the command.");
                        var token=Guid.NewGuid().ToString("N");
                        using var status=await Exchange(JsonSerializer.Serialize(new{action="Status",syncId=token}),syncId:token);
                        var snapshot=status.RootElement;
                        if(!snapshot.GetProperty("ok").GetBoolean()||!snapshot.TryGetProperty("servers",out _))
                            throw new InvalidDataException("Server identity could not be verified after a damaged reply.");
                        DesktopTrace.Log("CONTEXT","Server Control","The original server worker answered a fresh status check. No server command was replayed.");
                        using var original=JsonDocument.Parse(line);
                        if(original.RootElement.GetProperty("action").GetString()=="Status")
                            return JsonSerializer.SerializeToDocument(snapshot);
                        return JsonSerializer.SerializeToDocument(new {
                            ok=false,error="ECC recovered server status from the same worker. The previous request was not repeated. Check its result before retrying.",
                            servers=snapshot.GetProperty("servers"),logs=snapshot.GetProperty("logs"),
                            recoveries=snapshot.GetProperty("recoveries"),
                            discordEvents=snapshot.TryGetProperty("discordEvents",out var events)?events:(JsonElement?)null
                        });
                    }
                    if(syncId!=null && (!doc.RootElement.TryGetProperty("syncId",out var echoed) || echoed.ValueKind!=JsonValueKind.String ||
                        echoed.GetString()!=syncId)){
                        doc.Dispose();
                        continue;
                    }
                    ObserveWorker(doc.RootElement);
                    DesktopTrace.Spans(doc.RootElement,"ServerBridge.ps1",true);
                    if(doc.RootElement.TryGetProperty("recoveries",out var recoveries)&&recoveries.ValueKind==JsonValueKind.Array)
                        recoveryKeys=recoveries.EnumerateArray().Select(row=>row.GetProperty("prefix").GetString()!).ToArray();
                    if(!doc.RootElement.TryGetProperty("deferred",out var wait))return doc;
                    // Keep pending nonzero for shutdown and file operations. Only the
                    // serial pipe is lent to other profiles while this timer runs.
                    var resume=JsonSerializer.Serialize(new {action="Resume",token=wait.GetProperty("token").GetString()});
                    int seconds=wait.GetProperty("delay").GetInt32();
                    string name=wait.GetProperty("prefix").GetString()!;
                    doc.Dispose();
                    if(seconds is <1 or >300)throw new InvalidDataException();
                    DesktopTrace.Log("CONTEXT","Restart · ["+name+"]",$"Stop verified. Releasing the worker for {seconds} seconds before rechecking the profile.");
                    Interlocked.Increment(ref delayed);
                    gate.Release();
                    try{await Task.Delay(seconds*1000+25,shutdown);}
                    finally{
                        await gate.WaitAsync();
                        Interlocked.Decrement(ref delayed);
                    }
                    shutdown.ThrowIfCancellationRequested();
                    return await Exchange(resume);
                }
                if(progress!=null && output.StartsWith("PROGRESS-"+marker,StringComparison.Ordinal)){
                    try{progress(output[(9+marker.Length)..]);}
                    catch(JsonException){DesktopTrace.Log("WARN","Server Control","Skipped unreadable worker progress. Waiting for the final reply.");}
                }
            }
            throw new EndOfStreamException();
        }
        catch { failed=true; throw; }
    }

    internal async Task CloseAsync()
    {
        planningClosed=true;
        var timer=Stopwatch.StartNew();
        discord?.Dispose();
        discord=null;
        var process=worker;
        var reader=replies;
        replies=null;
        if(process is {HasExited:true})failed=true;
        worker=null;
        reader?.Dispose();
        detachSignal?.Dispose();
        detachSignal=null;
        if(process!=null)await Task.Run(()=>{
            using(process){
                try{
                    process.StandardInput.Close();
                    if(detached)return; // Preserve child console streams while games are still running.
                    if(!process.WaitForExit(3000))throw new TimeoutException("The previous worker is still closing. Check its status before starting ECC again.");
                }catch(IOException) when(process.HasExited){}
            }
        });
        DesktopTrace.Log("PERF","Shutdown","Released server worker and bot connection",timer.Elapsed.TotalMilliseconds);
    }
    public void Dispose()
    {
        planningClosed=true;
        detachSignal?.Dispose();
        discord?.Dispose();
        replies?.Dispose();
        if(worker==null)return;
        try {worker.StandardInput.Close();worker.WaitForExit(3000);} catch(IOException){}
        worker.Dispose();
        worker=null;
    }
}
