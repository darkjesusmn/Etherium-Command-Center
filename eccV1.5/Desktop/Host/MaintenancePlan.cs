using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed record MaintenanceTarget(string Prefix,string Revision,int Pid,long Started,string GameIdentity="")
{
    // A wrapper and its child may coincide within one profile only.
    internal int GamePid=>int.TryParse(GameIdentity?.Split(':')[0],out var pid)?pid:Pid;
    internal bool Owns(int pid)=>pid==Pid||pid==GamePid;
    internal bool Overlaps(MaintenanceTarget other)=>Owns(other.Pid)||Owns(other.GamePid);
}
internal sealed record MaintenanceStep(string Prefix,string Revision,string Kind,int Minutes,
    bool Discord,bool Players,bool Update,bool Backup,int Pid,long Started,string GameIdentity="")
{
    internal const string ManualUpdate="Use the game vendor installer outside ECC, then refresh the existing server files.";
}
internal sealed record MaintenanceResult(bool Ok,string Message,int Pid=0,long Started=0,bool NoSaveCommand=false,string GameIdentity="");
internal sealed record MaintenanceView(string id,string status,string prefix,long due,int minutes,string[] targets,
    string step,string current,int completed,int total,long waitUntil,string message,
    bool discord,bool players,bool update,bool backup,int confirmedStops,int confirmedStarts,string[] noSaveCommand);
internal enum MaintenanceReadiness { Ready, Wait, Conflict, Unavailable }

// DesktopSession owns the process lease. Only this native instance may advance its
// plan. A persisted claim without a receipt is ambiguous, even for a notification.
internal sealed class MaintenancePlan(string dataRoot,
    Func<MaintenanceStep,CancellationToken,Task<MaintenanceResult>> execute,Func<long>? utcMilliseconds=null,
    Func<MaintenanceReadiness>? access=null,Func<CancellationToken,string,Task<MaintenanceTarget[]>>? inspect=null)
{
    private sealed record Plan(string Id,string Status,string Prefix,long Due,int Minutes,MaintenanceTarget[] Targets,
        bool Discord,bool Players,bool Update,bool Backup,int Done,long WaitUntil,string Message,string[]? NoSaveCommand=null);
    private const string Area="Maintenance";
    private const string StorageError="Maintenance storage changed or is unavailable. Inspect Config/DesktopMaintenance.json and server status before reopening ECC.";
    private readonly string file=Path.Combine(dataRoot,"Config","DesktopMaintenance.json");
    private readonly SemaphoreSlim gate=new(1,1);
    private byte[]? saved;
    private long lastReceipt;
    private CancellationTokenSource? stopWaiting;
    private volatile Plan? plan;
    private volatile bool loaded,blocked,executing;
    private long Now=>utcMilliseconds?.Invoke()??DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
    internal bool Executing=>executing;
    internal bool Cancelling=>plan?.Status=="Cancelling";
    internal bool HoldAutomation=>!loaded||blocked||Busy||plan?.Status=="Review";
    internal bool Busy=>executing||plan is {Status:"Running" or "Countdown" or "Cancelling"}||
        plan is {Status:"Scheduled"} pending&&pending.Due<=Now;

    private static bool Valid(MaintenanceTarget t)=>t.Pid>0&&t.Started>0&&
        Regex.IsMatch(t.Prefix,@"\A[A-Z0-9_-]{1,32}\z")&&Regex.IsMatch(t.Revision,@"\A[A-F0-9]{64}\z");

    // Complete each phase across all pinned profiles before starting the next.
    private static string[] Phases(Plan p)
    {
        var list=new List<string>{"Preflight"};
        if(p.Discord)list.Add("Announce");
        if(p.Players)list.Add("Notice");
        list.AddRange(["Save","Stop"]);
        if(p.Backup)list.Add("Backup");
        // Keep historical step positions and shutdown counts when reviewing old receipts.
        if(p.Update)list.Add("Update");
        list.AddRange(["Verify","Start","Joinable"]);
        if(p.Discord)list.Add("Complete");
        return list.ToArray();
    }

    private static MaintenanceView View(Plan p)
    {
        var phases=Phases(p);
        int n=p.Targets.Length,total=n*phases.Length;
        bool end=p.Done==total;
        // Targets are processed in the same order in each phase. Count only durable
        // receipts, never an in-flight or failed action or a guess about current state.
        int Confirmed(string kind)=>Math.Clamp(p.Done-Array.IndexOf(phases,kind)*n,0,n);
        return new(p.Id,p.Status,p.Prefix,p.Due,p.Minutes,p.Targets.Select(t=>t.Prefix).ToArray(),
            end?"":p.WaitUntil>0?"Countdown":phases[p.Done/n],end||p.WaitUntil>0?"":p.Targets[p.Done%n].Prefix,
            p.Done,total,p.WaitUntil,p.Message,p.Discord,p.Players,p.Update,p.Backup,
            Confirmed("Stop"),Confirmed("Start"),p.NoSaveCommand??[]);
    }

    private static Plan Review(Plan p,string message)=>p with {Status="Review",Message=message};

    // Adapter messages may originate outside the host. Never copy them into a
    // durable receipt or return them through the operations status channel.
    private static string Unconfirmed(string kind)=>kind switch{
        "Preflight"=>"Check process ownership, profile revision and support for the selected options.",
        "Announce" or "Complete"=>"Check Discord permissions and actual delivery before sending any further notice.",
        "Notice"=>"Verify player notice delivery and chat support before proceeding.",
        "Save" or "Stop"=>"Check the game's save and shutdown state. Do not force a restart.",
        "Backup"=>"Check for a fresh, usable backup before proceeding.",
        "Update" or "Verify"=>"Inspect installed files and update status before restarting.",
        "Start" or "Joinable"=>"Check process ownership, startup logs and joinability before restarting.",
        _=>"Inspect the server before closing review."
    };

    private static string PreflightAdvice(string reason)=>reason switch{
        MaintenanceStep.ManualUpdate=>MaintenanceStep.ManualUpdate,
        "Backup checks need an existing local Hytale backup folder."=>"Backup verification requires a configured local Hytale backup folder.",
        "This game has no supported joinability check."=>"ECC cannot verify this game's startup. Use manual server control.",
        "Player notices are unavailable for this server."=>"Configure a supported chat command or turn off player notices.",
        "Configure graceful stdin or API shutdown before scheduling maintenance."=>"Graceful shutdown is unavailable. Check the saved shutdown method.",
        _=>Unconfirmed("Preflight")
    };

    private byte[]? Read()
    {
        DiagnosticExports.Check(file);
        try{
            using var stream=File.OpenRead(file);
            if(stream.Length is <1 or >131072)throw new InvalidDataException();
            var data=new byte[(int)stream.Length];
            stream.ReadExactly(data);
            return data;
        }catch(FileNotFoundException){return null;}
        catch(DirectoryNotFoundException){return null;}
    }

    private async Task Load()
    {
        if(loaded)return;
        try{
            var prior=await Task.Run(()=>{
                saved=Read();
                if(saved==null)return null;
                var p=JsonSerializer.Deserialize<Plan>(saved)??throw new InvalidDataException();
                if(!Guid.TryParseExact(p.Id,"N",out _)||p.Targets.Length is <1 or >256||!p.Targets.All(Valid)||
                   p.Targets.DistinctBy(t=>t.Prefix).Count()!=p.Targets.Length||
                   p.NoSaveCommand is {} skips&&(skips.Length>p.Targets.Length||
                       skips.Distinct().Count()!=skips.Length||skips.Except(p.Targets.Select(t=>t.Prefix)).Any())||
                   (p.Prefix!="*"&&(p.Targets.Length!=1||p.Prefix!=p.Targets[0].Prefix))||
                   p.Minutes is <1 or >1440||p.Done<0||p.Done>Phases(p).Length*p.Targets.Length||
                   p.Status is not ("Scheduled" or "Running" or "Countdown" or "Cancelling" or "Review" or "Cancelled" or "Completed" or "Recovered"))
                    throw new InvalidDataException();
                return p;
            });
            plan=prior;
            if(prior is {Status:"Scheduled" or "Running" or "Countdown" or "Cancelling"})
                await Commit(Review(prior,prior.Update?
                    "Legacy update paused. Check server processes, notices and installed files before recovery. "+MaintenanceStep.ManualUpdate:
                    "Desktop session ended. Check the current step, server processes and notices. No action will repeat automatically."));
        }catch(Exception ex){Block(ex);}
        finally{loaded=true;}
    }

    private void Block(Exception ex)
    {
        blocked=true;
        if(plan!=null)plan=Review(plan,StorageError);
        DesktopTrace.Log("ERROR",Area,"Stopped maintenance after a checkpoint error ("+ex.GetType().Name+").");
    }

    private async Task Commit(Plan next)
    {
        if(blocked)throw new InvalidOperationException(StorageError);
        try{
            saved=await Task.Run(()=>{
                var bytes=JsonSerializer.SerializeToUtf8Bytes(next);
                StorageInventory.CheckOwnership(dataRoot);
                var old=Read();
                if(saved==null?old!=null:old==null||!old.AsSpan().SequenceEqual(saved))throw new IOException();
                Directory.CreateDirectory(Path.GetDirectoryName(file)!);
                var temp=file+"."+Guid.NewGuid().ToString("N")+".tmp";
                try{
                    using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                        stream.Write(bytes);
                        stream.Flush(true);
                    }
                    StorageInventory.CheckOwnership(dataRoot);
                    File.Move(temp,file,overwrite:old!=null);
                }finally{if(File.Exists(temp))File.Delete(temp);}
                return bytes;
            });
            plan=next;
            lastReceipt=Now;
            var view=View(next);
            DesktopTrace.Log(next.Status=="Review"?"ERROR":"CONTEXT",Area,
                $"Maintenance {view.status}. {view.completed} of {view.total} steps confirmed. {view.step} {view.current}");
        }catch(Exception ex){
            Block(ex);
            throw new InvalidOperationException(StorageError);
        }
    }

    private Plan Schedule(JsonElement input,MaintenanceTarget[] running)
    {
        const string issue="Choose a running profile, a start within one year and a countdown of 1 to 1440 whole minutes.";
        static bool Allowed(JsonElement row,params string[] fields){
            if(row.ValueKind!=JsonValueKind.Object)return false;
            var remaining=new HashSet<string>(fields,StringComparer.Ordinal);
            return row.EnumerateObject().All(pair=>remaining.Remove(pair.Name));
        }
        bool Flag(string name,bool fallback)=>!input.TryGetProperty(name,out var value)?fallback:
            value.ValueKind is JsonValueKind.True or JsonValueKind.False?value.GetBoolean():throw new InvalidOperationException(issue);
        long now=Now;
        if(!Allowed(input,"op","prefix","due","minutes","discord","players","update","backup","targets")||
           input.TryGetProperty("op",out var op)&&!op.ValueEquals("Schedule")||
           input.TryGetProperty("targets",out var rows)&&(rows.ValueKind!=JsonValueKind.Array||
               rows.EnumerateArray().Any(row=>!Allowed(row,"prefix","revision","pid","started","gameIdentity")))||
           !input.TryGetProperty("prefix",out var key)||key.ValueKind!=JsonValueKind.String||key.GetString() is not string prefix||
           !input.TryGetProperty("due",out var date)||date.ValueKind!=JsonValueKind.Number||!date.TryGetInt64(out long due)||
           due<now-60_000||due>now+365L*86_400_000||
           !input.TryGetProperty("minutes",out var time)||time.ValueKind!=JsonValueKind.Number||
           !time.TryGetInt32(out int minutes)||minutes is <1 or >1440)throw new InvalidOperationException(issue);
        if(Flag("update",false))throw new InvalidOperationException(MaintenanceStep.ManualUpdate);
        var targets=running.Where(t=>prefix=="*"||t.Prefix==prefix).OrderBy(t=>t.Prefix,StringComparer.Ordinal).ToArray();
        if(targets.Length is <1 or >256||!targets.All(Valid)||targets.DistinctBy(t=>t.Prefix).Count()!=targets.Length||
           targets.Any(t=>running.Any(other=>t.Prefix!=other.Prefix&&t.Overlaps(other))))
            throw new InvalidOperationException("Refresh the running server list and check profile ownership before scheduling.");
        return new(Guid.NewGuid().ToString("N"),"Scheduled",prefix,due,minutes,targets,
            Flag("discord",true),Flag("players",true),false,Flag("backup",false),0,0,
            "Keep this ECC session running. The countdown begins after preflight and selected notices.");
    }

    internal async Task<MaintenanceView?> HandleAsync(string op,JsonElement input,MaintenanceTarget[] running,CancellationToken shutdown)
    {
        await gate.WaitAsync(shutdown);
        try{
            await Load();
            if(blocked&&(op!="List"||plan==null))throw new InvalidOperationException(StorageError);
            if(op=="List")return plan==null?null:View(plan);
            shutdown.ThrowIfCancellationRequested();
            var p=plan;
            if(op=="Schedule"){
                if(p!=null&&p.Status is not ("Cancelled" or "Recovered" or "Completed"))
                    throw new InvalidOperationException("Finish, cancel or review the existing maintenance plan first.");
                await Commit(Schedule(input,running));
            }else{
                if(p==null||input.ValueKind!=JsonValueKind.Object||!input.TryGetProperty("id",out var id)||
                   id.ValueKind!=JsonValueKind.String||id.GetString()!=p.Id)
                    throw new InvalidOperationException("Maintenance changed. Refresh and review the current plan.");
                if(op=="Cancel"&&p.Status is "Scheduled" or "Running" or "Countdown"){
                    await Commit(executing?p with {Status="Cancelling",Message="Waiting for the active step to settle."}:Cancel(p));
                    stopWaiting?.Cancel();
                }else if(op=="Recover"&&p.Status=="Review"&&!executing){
                    await Commit(p with {Status="Recovered",Message="Review acknowledged. No action was retried or rolled back."});
                }else throw new InvalidOperationException("This action is unavailable for the current maintenance state.");
            }
            return View(plan!);
        }finally{gate.Release();}
    }

    private static Plan Cancel(Plan p)=>p.Done>Array.IndexOf(Phases(p),"Stop")*p.Targets.Length?
        Review(p,"Cancelled after shutdown began. Inspect stopped servers, update state and notices before closing review."):
        p with {Status="Cancelled",Message="Cancelled before shutdown. Earlier notices remain in effect."};

    private MaintenanceReadiness Access=>access?.Invoke()??MaintenanceReadiness.Ready;
    private const string Conflict="Another operation, shutdown or recovery interrupted maintenance. Check server ownership and completed steps before rescheduling.";
    private const string TargetChanged="The reviewed server set, launch or profile changed. Check the running servers before rescheduling.";

    // A tick claims at most one effect. Release the state lock during the adapter
    // call so List and Cancel stay responsive. Never abandon a pending dispatch
    // and start another operation against the same worker.
    internal async Task TickAsync(CancellationToken shutdown)
    {
        if(blocked||executing||shutdown.IsCancellationRequested)return;
        if(loaded&&plan is not {Status:"Scheduled" or "Running" or "Countdown"})return;
        if(!await gate.WaitAsync(0))return;
        long stamp=Stopwatch.GetTimestamp();
        bool claimed=false;
        try{
            await Load();
            if(blocked||executing||shutdown.IsCancellationRequested||
               plan is not {Status:"Scheduled" or "Running" or "Countdown"} p)return;
            var ready=Access;
            if(ready==MaintenanceReadiness.Unavailable){
                await Commit(Review(p,Conflict));
                return;
            }
            if(p.Status=="Scheduled"&&p.Due>Now)return;
            if(ready==MaintenanceReadiness.Conflict){
                await Commit(Review(p,Conflict));
                return;
            }
            long expected=p.Status switch{"Scheduled"=>p.Due,"Countdown"=>p.WaitUntil,_=>lastReceipt};
            if(Now-expected>300_000||Now<lastReceipt){
                await Commit(Review(p,"The maintenance window was missed. Check server status and reschedule."));
                return;
            }
            if(ready==MaintenanceReadiness.Wait||p.WaitUntil>Now)return;
            var phases=Phases(p);
            int n=p.Targets.Length,index=p.Done%n;
            var target=p.Targets[index];
            string kind=phases[p.Done/n];
            var step=new MaintenanceStep(target.Prefix,target.Revision,kind,p.Minutes,p.Discord,p.Players,p.Update,p.Backup,target.Pid,target.Started,target.GameIdentity);
            executing=claimed=true;
            DesktopTrace.Log("DEBUG",Area,$"Claiming {kind} for [{target.Prefix}] before dispatch.");
            await Commit(p with {Status="Running",WaitUntil=0,Message="Checking the current step. Cancellation waits for its result."});
            // Backup checks and joinability polling can stop cooperatively. Other
            // effects, especially a graceful exit, must settle without interruption.
            if(kind is "Backup" or "Joinable")stopWaiting=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            gate.Release();
            MaintenanceResult? result=null;
            string? refusal=null;
            try{
                shutdown.ThrowIfCancellationRequested();
                // Recheck the entire reviewed scope before the first effect and
                // again after the waiting period, before any server shuts down.
                if(inspect!=null&&index==0&&kind is "Preflight" or "Save" or "Stop"){
                    var current=await inspect(shutdown,p.Prefix);
                    if(!current.OrderBy(t=>t.Prefix,StringComparer.Ordinal).SequenceEqual(p.Targets))
                        refusal=TargetChanged;
                }
                if(Access is MaintenanceReadiness.Conflict or MaintenanceReadiness.Unavailable)refusal=Conflict;
                if(refusal==null&&!Cancelling&&!blocked&&!shutdown.IsCancellationRequested)
                    result=await execute(step,stopWaiting?.Token??shutdown);
            }catch(OperationCanceledException) when(stopWaiting?.IsCancellationRequested==true){
                result=new(false,"Step cancelled. Inspect the server and installed files before closing review.");
            }catch(Exception ex){
                DesktopTrace.Log("ERROR",Area,$"{kind} interrupted ({ex.GetType().Name}).");
                result=new(false,"The step was interrupted. Verify its outcome before recovery.");
            }finally{await gate.WaitAsync();}
            if(blocked)return;
            p=plan!;
            if(result==null){
                await Commit(Cancelling?Cancel(p):Review(p,refusal??Conflict));
                return;
            }
            if(!result.Ok||kind=="Start"&&(result.Pid<=0||result.Started<=target.Started||
                p.Targets.Take(index).Any(t=>t.Overlaps(target with {Pid=result.Pid,GameIdentity=result.GameIdentity})))){
                string label=kind=="Save"?"Save policy check":kind;
                var advice=kind=="Preflight"?PreflightAdvice(result.Message):Unconfirmed(kind);
                await Commit(Review(p,(Cancelling?"Cancellation requested. ":"")+$"{label} unconfirmed for {target.Prefix}. "+advice));
                return;
            }
            if(kind=="Preflight"&&result.NoSaveCommand)
                p=p with {NoSaveCommand=[..p.NoSaveCommand??[],target.Prefix]};
            if(kind=="Start"){
                var targets=p.Targets.ToArray();
                targets[index]=target with {Pid=result.Pid,Started=result.Started,GameIdentity=result.GameIdentity};
                p=p with {Targets=targets};
            }
            p=p with {Done=p.Done+1,Message=kind=="Save"?
                $"Save policy checked for {target.Prefix}. Configured save commands run during shutdown.":$"{kind} confirmed for {target.Prefix}."};
            if(p.Done==n*phases.Length)p=p with {Status="Completed",Message="Maintenance finished. Joinability was confirmed for each restarted server."};
            else if(p.Status=="Cancelling")p=Cancel(p);
            else if(shutdown.IsCancellationRequested)p=Review(p,"Desktop shutdown interrupted the plan. Check server status.");
            else if(p.Done==Array.IndexOf(phases,"Save")*n)
                p=p with {Status="Countdown",WaitUntil=Now+p.Minutes*60_000L,Message="Waiting for the countdown before saving."};
            await Commit(p);
        }catch(InvalidOperationException) when(blocked){}
        catch(Exception ex){Block(ex);}
        finally{
            if(claimed){
                stopWaiting?.Dispose();
                stopWaiting=null;
                executing=false;
                DesktopTrace.Log("PERF",Area,"Claim, execution and receipt",Stopwatch.GetElapsedTime(stamp).TotalMilliseconds);
            }
            gate.Release();
        }
    }
}
