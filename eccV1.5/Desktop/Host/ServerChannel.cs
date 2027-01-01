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
    // A stopped profile can share its config directory with a running game.
    // Hold new launches until the worker checks these owners and finishes the restore.
    private bool restoringConfig;
    internal string[] ConfigOwners()=>running.Concat(recoveryKeys).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    private bool InUse(string prefix)=>running.Contains(prefix)||recoveryKeys.Contains(prefix,StringComparer.OrdinalIgnoreCase);
    internal bool BeginProfileChange(string prefix,bool restore=false){
        if(restoringConfig || MaintenanceBusy || failed || pending!=0 || InUse(prefix) || Exiting ||
           (restore && (LostWorker || PausedForRecovery || updating.Count!=0)) || !updating.Add(prefix))return false;
        restoringConfig=restore;
        return true;
    }
    internal void EndProfileChange(string prefix){
        if(updating.Remove(prefix))restoringConfig=false;
    }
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
                id=body.GetProperty("requestId").GetInt32();
                var payload=body.GetProperty("profile");
                JsonElement? Field(string key)=>payload.TryGetProperty(key,out var v)?v:null;
                var operation=action=="Send"?(Field("mode")?.GetString()=="chat"?"Live Logs · Chat":"Live Logs · Command"):"Server Control · "+action;
                area=DesktopTrace.Context(operation,id,payload);
                void Refuse(string text){
                    DesktopTrace.RefusedBeforeDispatch(area,text,timer.Elapsed.TotalMilliseconds);
                    post(JsonSerializer.Serialize(new {requestId=id,ok=false,serverLost=LostWorker,error=text,reported=true}));
                }
                if((Exiting || PausedForRecovery) && action is "Start" or "Restart" or "Priority"){
                    Refuse("Finish recovery or shutdown before launching a server. Review paused actions in Operations.");
                    return;
                }
                if(MaintenanceBusy && !Exiting && action!="Status"){
                    Refuse("Wait for maintenance to finish or cancel it in Operations.");
                    return;
                }
                var reviewedExit=Exiting;
                var reviewedRecovery=PausedForRecovery;
                changing=action!="Status";
                if (changing) pending++;
                if(action is "Start" or "Restart" or "Preflight" && (restoringConfig||updating.Contains(Field("prefix")?.GetString()??""))){
                    Refuse("Wait until the game tool finishes updating the profile. Confirm the installed version before starting.");
                    return;
                }
                if(action is "Start" or "Restart" or "Stop" or "Preflight"){
                    var key=Field("prefix")?.GetString();
                    var reason=string.IsNullOrWhiteSpace(key)?"Select a saved profile.":
                        // The reviewed shutdown sequence marks Exiting before it stops owned PIDs.
                        action!="Stop" && (Exiting||PausedForRecovery)?"Server control is closing or recovering.":
                        // A lost channel does not establish whether the game is still running.
                        failed?"Server control disconnected. Check the game process and last log entries before restarting ECC or repeating a command.":
                        manualTargets.Contains(key)?"An operation is already pending for this server.":
                        manualTargets.Count>=32?"Server queue is full. Wait for an operation to finish.":null;
                    if(reason!=null){
                        Refuse(reason);
                        return;
                    }
                    manualTargets.Add(key!);
                    reserved=key;
                }
                if(changing)DesktopTrace.Log("DEBUG",area,"Queued for the server worker. Process ownership will be checked before delivery.");
                var line=JsonSerializer.Serialize(new {action,prefix=Field("prefix"),profileRevision=Field("profileRevision"),
                    pid=Field("pid"),started=Field("started"),gameIdentity=Field("gameIdentity"),mode=Field("mode"),text=Field("text"),op=Field("op"),
                    verbose=(action is "Transport" or "Send") && Field("verbose")?.ValueKind==JsonValueKind.True,
                    protocol=action=="Transport"?Field("protocol"):null,route=action=="Send"?Field("route"):null});
                await gate.WaitAsync(shutdown);
                try
                {
                    if (generation!=page || shutdown.IsCancellationRequested) {
                        DesktopTrace.Log("CONTEXT",area,"The page closed or ECC began shutting down while this request was queued. No command was sent.");
                        DesktopTrace.Log("PERF",area,"Wait before cancellation",timer.Elapsed.TotalMilliseconds);
                        return;
                    }
                    if(changing&&((MaintenanceBusy&&!Exiting)||(!reviewedExit&&Exiting)||(!reviewedRecovery&&PausedForRecovery))){
                        Refuse("Maintenance, recovery or shutdown began while queued. Review Server Control before retrying.");
                        return;
                    }
                    if(reserved!=null && (restoringConfig || updating.Contains(reserved))){
                        Refuse("Wait for the current profile change to finish. Review Server Control before retrying.");
                        return;
                    }
                    string? actor=null;
                    if(payload.TryGetProperty("lanTicket",out var ticket)){
                        // The browser session can expire while a live workspace request waits for this gate.
                        var operationKey=action=="Send"?"send."+Field("mode")?.GetString():action;
                        var serverKey=action is "Send" or "Players" or "Transport"?Field("prefix")?.GetString():reserved;
                        actor=BrowserTickets?.Check(ticket.GetString()??"",operationKey,serverKey??"");
                        if(actor==null){
                            Refuse("Browser authorization expired or was revoked. Sign in and check the server.");
                            return;
                        }
                        DesktopTrace.Log("DEBUG",area,"Rechecked browser authorization at worker dispatch.");
                    }
                    // Reject stale channels before reporting an empty status as a successful refresh.
                    if (failed || worker is {HasExited:true})
                        throw new ChannelFailure(DesktopTrace.Failure(area,worker is {HasExited:true}?"server.exit":"server.disconnected",timer.Elapsed.TotalMilliseconds));
                    if (worker==null && !changing){
                        // Only trace an explicit authorized browser request here.
                        // Routine idle polls must stay off the per-request log path.
                        if(actor!=null){
                            DesktopTrace.Log("CONTEXT",area,"Browser authorization confirmed. No worker has started. The server list is empty and no command was dispatched.");
                            DesktopTrace.Log("PERF",area,"Authorization and queue wait before returning the empty server list",timer.Elapsed.TotalMilliseconds);
                        }
                        response=JsonSerializer.Serialize(new { requestId=id, ok=true, servers=Array.Empty<object>() });
                    }
                    else
                    {
                        var waited=timer.ElapsedMilliseconds;
                        var delivered=await Task.Run(async ()=>{
                            using var reply=await Exchange(line,area:area);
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
                            // Preserve the worker's refusal, but never leave the operator with an empty error.
                            var reason=ok?null:result.GetProperty("error").GetString();
                            if(!ok && string.IsNullOrWhiteSpace(reason))reason="The worker declined the request without a reason. Check server status and the Journal before retrying.";
                            var jsonReply=JsonSerializer.Serialize(new {requestId=id,ok,servers,logs,recoveries=result.GetProperty("recoveries"),result=delivery,error=reason});
                            DesktopTrace.Server(area,action,result,waited,timer,logs?.GetArrayLength()??0);
                            // The worker result above owns the incident. Record the
                            // route without producing another alert or naming a user.
                            if(actor!=null)DesktopTrace.Log("CONTEXT",area,ok?"The authorized browser request completed.":"The authorized browser request returned a refusal. See the linked worker result.");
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
                // Only forward a catalog message. Exchange already recorded transport failures once.
                var error=ex is ChannelFailure known?known.Message:DesktopTrace.Failure(area,"server.response",timer.Elapsed.TotalMilliseconds);
                response=JsonSerializer.Serialize(new {requestId=id,ok=false,serverLost=LostWorker,error,reported=true});
            }
            catch(Exception) {return;}
            finally {
                if(reserved!=null)manualTargets.Remove(reserved);
                if(changing)pending--;
            }
            if(generation==page && !shutdown.IsCancellationRequested)post(response);

    }

    // Keep the IOException contract for callers without forwarding raw exception details.
    private sealed class ChannelFailure(string message):IOException(message) { }

    // A dead worker can also surface as a timeout or broken pipe. Prefer the observed exit.
    private static string ChannelCode(Exception failure,string phase,bool exited)=>failure switch {
        JsonException or InvalidDataException or KeyNotFoundException or FormatException=>"server.invalid",
        _ when exited && phase=="server.pipe"=>"server.bootstrap",
        _ when exited=>"server.exit",
        OperationCanceledException or TimeoutException when phase=="server.pipe"=>"server.connectTimeout",
        OperationCanceledException or TimeoutException=>"server.timeout",
        _=>phase
    };

    private async Task<JsonDocument> Exchange(string line,Action<string>? progress=null,string? syncId=null,string area="Server Control")
    {
        // Record the failing operation locally because deferred restarts can lend the gate to other requests.
        var timer=Stopwatch.StartNew();
        string phase="server.disconnected";
        try
        {
            if(failed)throw new IOException();
            if (worker==null)
            {
                // Separate process setup from creation of private communication handles.
                phase="server.spawn";
                var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"))
                {
                    UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=dataRoot,
                    RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true,
                    StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8
                };
                info.Environment.Remove("PSModulePath");
                info.Environment["ECC_SERVER_NONCE"]=nonce;
                info.Environment["ECC_SHUTDOWN_PUMP"]="1";
                phase="server.pipe";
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
                // A successful launch still needs a private connection before any command can be sent.
                phase="server.spawn";
                worker=Process.Start(info)??throw new IOException();
                phase="server.pipe";
                _=worker.StandardOutput.BaseStream.CopyToAsync(Stream.Null);
                _=worker.StandardError.BaseStream.CopyToAsync(Stream.Null);
                using var startup=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
                startup.CancelAfter(TimeSpan.FromSeconds(15));
                await pipe.WaitForConnectionAsync(startup.Token);
            }
            using var deadline=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            deadline.CancelAfter(syncId!=null?TimeSpan.FromSeconds(20):
                line.StartsWith("{\"action\":\"Status\"",StringComparison.Ordinal)?TimeSpan.FromSeconds(60):TimeSpan.FromMinutes(10));
            // Even a failed write might have delivered the command. Never replay it here.
            phase="server.delivery";
            await worker.StandardInput.WriteLineAsync(line.AsMemory(),deadline.Token);
            phase="server.disconnected";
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
                    // A continuation has the same delivery uncertainty as the initial request.
                    phase="server.delivery";
                    await worker.StandardInput.WriteLineAsync(("CONTINUE-"+ticket).AsMemory(),deadline.Token);
                    phase="server.disconnected";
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
                        var position=ex.BytePositionInLine is long offset?$" at byte offset {offset}":" during structure validation";
                        DesktopTrace.Log("CONTEXT",area,$"Worker reply failed{position} ({output.Length} characters). Checking ownership without repeating the command.");
                        var token=Guid.NewGuid().ToString("N");
                        using var status=await Exchange(JsonSerializer.Serialize(new{action="Status",syncId=token}),syncId:token,area:area);
                        var snapshot=status.RootElement;
                        if(!snapshot.GetProperty("ok").GetBoolean()||!snapshot.TryGetProperty("servers",out _))
                            throw new InvalidDataException("Server identity could not be verified after a damaged reply.");
                        DesktopTrace.Log("CONTEXT",area,"The original server worker answered a fresh status check. No server command was replayed.");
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
                    // Fast polls are aggregated. A manual action must retain its
                    // own request number, even if a retry borrows this channel.
                    bool background=area=="Server Control"||area.StartsWith("Server Control · Status ·",StringComparison.Ordinal);
                    DesktopTrace.Spans(doc.RootElement,background?"ServerBridge.ps1":area,background,
                        !doc.RootElement.GetProperty("ok").GetBoolean());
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
                    return await Exchange(resume,area:area);
                }
                if(progress!=null && output.StartsWith("PROGRESS-"+marker,StringComparison.Ordinal)){
                    try{progress(output[(9+marker.Length)..]);}
                    catch(JsonException){DesktopTrace.Log("WARN","Server Control","Skipped unreadable worker progress. Waiting for the final reply.");}
                }
            }
            throw new EndOfStreamException();
        }
        // Recursive snapshot and restart calls already reported their own failures. Shutdown
        // cancellation is intentional and must not be presented as a request timeout.
        catch(ChannelFailure){failed=true;throw;}
        catch(Exception) when(shutdown.IsCancellationRequested){failed=true;throw;}
        catch(Exception ex){
            failed=true;
            // A worker can be disposed during shutdown. A missing exit code
            // must never mask the original failure or trigger another send.
            int? exitCode=null;
            try{if(worker is {HasExited:true})exitCode=worker.ExitCode;}
            catch(Exception observed) when(observed is InvalidOperationException or System.ComponentModel.Win32Exception){}
            var code=ChannelCode(ex,phase,exitCode.HasValue);
            throw new ChannelFailure(DesktopTrace.TransportFailure(area,code,timer.Elapsed.TotalMilliseconds,exitCode,ex as JsonException));
        }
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
