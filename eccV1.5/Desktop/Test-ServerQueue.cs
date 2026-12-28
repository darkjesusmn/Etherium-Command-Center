using System.Text.Json;
namespace Ecc.Desktop;
internal sealed partial class ServerChannel
{
    [STAThread]
    static int Main(string[] args)
    {
        SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        var check=args.Length==3 && args[2]=="transport" ? VerifyTransport(args[0],args[1]) :
            File.Exists(Path.Combine(args[1],"SyntheticGame","maintenance.fixture"))
            ?VerifyCycle(args[0],args[1]):VerifyQueue(args[0],args[1]);
        var limit=Environment.TickCount64+90000;
        while(!check.IsCompleted){
            if(Environment.TickCount64>limit)throw new TimeoutException();
            Application.DoEvents();
            Thread.Sleep(1);
        }
        check.GetAwaiter().GetResult();
        return 0;
    }

    static async Task VerifyQueue(string source,string fixture)
    {
        using var cancel=new CancellationTokenSource();
        using var channel=new ServerChannel(source,fixture,cancel.Token);
        var replies=new List<JsonElement>();
        int id=0;
        Task Send(string action,string prefix)=>channel.DispatchManual("server."+action,
            JsonSerializer.SerializeToElement(new{requestId=++id,profile=new{prefix}}),channel.page,
            json=>replies.Add(JsonSerializer.Deserialize<JsonElement>(json)));
        static void Require(bool condition,string reason){
            if(!condition)throw new InvalidOperationException(reason);
        }
        void Refusal(string fragment){
            var row=replies.Single();
            Require(row.GetProperty("requestId").GetInt32()==id&&!row.GetProperty("ok").GetBoolean()
                &&row.GetProperty("error").GetString()!.Contains(fragment),row.ToString());
            replies.Clear();
        }
        void Clear(){
            Require(!channel.Working && !channel.Busy && channel.manualTargets.Count==0
                && channel.gate.CurrentCount==1 && replies.Count==0,"Reservation, gate or response leaked");
        }
        // Keep startup and uncertain delivery distinguishable even for identical transport errors.
        foreach(var phase in new[]{"server.spawn","server.pipe","server.delivery","server.disconnected"})
            Require(ChannelCode(new IOException("private fixture text"),phase,false)==phase,"Lost communication phase");
        Require(ChannelCode(new OperationCanceledException(),"server.pipe",false)=="server.connectTimeout","Startup deadline");
        Require(ChannelCode(new OperationCanceledException(),"server.delivery",false)=="server.timeout","Delivery deadline");
        Require(ChannelCode(new EndOfStreamException(),"server.disconnected",true)=="server.exit","Observed exit");
        Require(ChannelCode(new OperationCanceledException(),"server.pipe",true)=="server.bootstrap","Exited before connection");
        Require(ChannelCode(new JsonException(),"server.disconnected",false)=="server.invalid","Damaged reply");
        // A stale status refresh must not claim every game stopped or start a second worker.
        using(var lost=new ServerChannel(source,fixture,cancel.Token)){
            lost.failed=true;
            JsonElement answer=default;
            await lost.DispatchManual("server.status",JsonSerializer.SerializeToElement(new{requestId=42,profile=new{}}),lost.page,
                json=>answer=JsonSerializer.Deserialize<JsonElement>(json));
            Require(!answer.GetProperty("ok").GetBoolean() && answer.GetProperty("serverLost").GetBoolean()
                && !string.IsNullOrWhiteSpace(answer.GetProperty("error").GetString())
                && lost.worker==null && lost.gate.CurrentCount==1,"Lost worker reported as a healthy snapshot");
        }
        Require(channel.UpdateBlocker()==null && !await channel.ConfirmUpdateIdleAsync(),"Missing shutdown reservation");
        foreach(var packet in new object[]{new{ok=false,servers=Array.Empty<int>(),recoveries=Array.Empty<int>()},
            new{ok=true,servers=Array.Empty<int>()},new{ok=true,servers=new[]{new{players=1}},recoveries=Array.Empty<int>()},
            new{ok=true,servers=Array.Empty<int>(),recoveries=new[]{"FIX"}}})
            Require(!EmptyStatus(JsonSerializer.SerializeToElement(packet)),"Accepted incomplete or busy worker packet");
        Require(channel.BeginProfileChange("FIX") && channel.UpdateBlocker()!=null,"Profile write bypassed update check");
        channel.EndProfileChange("FIX");
        channel.recoveryKeys=["FIX"];
        Require(channel.UpdateBlocker()!=null,"Restart bypassed update check");
        channel.recoveryKeys=[];
        await channel.gate.WaitAsync();
        var queued=Enumerable.Range(0,32).Select(i=>Send("start","TEST"+i)).ToArray();
        Require(channel.pending==32&&channel.manualTargets.Count==32&&channel.Working,"Capacity");
        Require(channel.UpdateBlocker()!=null,"Accepted queued work");
        await Send("restart","test0"); Refusal("already pending");
        await Send("preflight","EXTRA"); Refusal("queue is full");
        channel.page++;
        channel.gate.Release();
        await Task.WhenAll(queued);
        Clear();
        Require(channel.worker==null,"Stale requests reached worker");
        foreach(bool recovery in new[]{true,false}){
            foreach(string action in new[]{"start","restart","priority","preflight"}){
                await channel.gate.WaitAsync();
                var queuedRequest=Send(action,"TEST0");
                Require(!queuedRequest.IsCompleted,"Request did not queue");
                channel.PausedForRecovery=recovery;
                channel.Exiting=!recovery;
                channel.gate.Release();
                await queuedRequest;
                Refusal("before dispatch");
                await Send(action,"TEST0");
                Refusal(action=="preflight"?"closing":"Finish recovery");
                channel.PausedForRecovery=channel.Exiting=false;
                Clear();
            }
        }
        Require(channel.worker==null,"Blocked requests reached worker");
        using(var me=System.Diagnostics.Process.GetCurrentProcess()){
            var started=new DateTimeOffset(me.StartTime).ToUnixTimeMilliseconds();
            var log=Path.Combine(fixture,"latest.log");
            File.WriteAllText(log,"[Server thread/INFO]: Done (0.001s)! For help, type help\n");
            var reader=new Ecc.BoundedLogReader(log,true,65536);
            Require(reader.Read(4096,1).Length==0,"Replayed stale startup");
            File.AppendAllText(log,"[Server thread/INFO]: <Player> Done (2s)! For help\n"+
                "[24Dec2026 16:23:55.000] [Server thread/INFO] [net.minecraft.server.dedicated.DedicatedServer/]: Done (2.982s)! For help, type help\n");
            var lines=reader.Read(65536,512);
            Require(lines.Length==2&&MinecraftMilestone(lines[0])==null&&MinecraftMilestone(lines[1])?.Contains("unverified")==true,"Read-only markers");
            Require(MinecraftMilestone("[Server thread/INFO] [net.minecraft.server.MinecraftServer/]: ThreadedAnvilChunkStorage: All dimensions are saved")?.Contains("saved all dimensions")==true,"Modded save marker");
            void Snapshot(long born)=>channel.RememberLaunches(JsonSerializer.SerializeToElement(new[]{new{pid=me.Id,started=born,prefix="TEST",observationPath=log}}));
            Snapshot(started);
            Require((await channel.CheckLastProcesses()).Length==1,"Owned process lost");
            using(var end=new CancellationTokenSource()){
                using var observer=new ServerChannel(source,fixture,end.Token);
                observer.observedLaunches=channel.observedLaunches;
                observer.failed=true;
                var observed=new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
                var watching=observer.WatchObservations(packet=>observed.TrySetResult(packet));
                await Task.Delay(2300);
                Require(!observed.Task.IsCompleted,"Observer replayed old Done");
                File.AppendAllText(log,"[Server thread/INFO]: <Test> secret-from-chat\n[Server thread/INFO]: Done (3.4s)! For help, type help\n");
                var packet=await observed.Task.WaitAsync(TimeSpan.FromSeconds(6));
                Require(packet.Contains("Minecraft logged Done")&&!packet.Contains("secret-from-chat")&&
                    observer.LostWorker&&!observer.running.Any(),"Observer exposed raw text or acquired server control");
                end.Cancel();
                await watching;
                Console.WriteLine("PASS disconnected observer saw fresh Done without exposing chat or acquiring control");
            }
            channel.RememberLaunches(JsonSerializer.SerializeToElement(new[]{new{prefix="TEST",unknown=true,pid=0}}));
            Require((await channel.CheckLastProcesses()).Length==1,"Unknown cleared ownership");
            Snapshot(started-1);
            Require((await channel.CheckLastProcesses()).Length==0,"Reused PID mistaken for owner");
            Console.WriteLine("PASS advisory log cursor, stale and forged Done rejection, owned process and reused PID checks");
        }
        channel.Exiting=true;
        await Send("stop","TEST0");
        Refusal("Server process changed");
        Require(channel.worker is {HasExited:false}&&!channel.LostWorker,"Stop did not reach worker");
        channel.Exiting=false;
        var revision=Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(Path.Combine(fixture,"Profiles","Console_Fixture.json"))));
        async Task<JsonElement> Invoke(string action,object payload){
            JsonElement result=default;
            await channel.DispatchManual("server."+action,JsonSerializer.SerializeToElement(new{requestId=++id,profile=payload}),channel.page,
                json=>result=JsonSerializer.Deserialize<JsonElement>(json));
            Require(result.GetProperty("ok").GetBoolean(),result.ToString());
            return result;
        }
        var row=(await Invoke("start",new{prefix="FIX",profileRevision=revision})).GetProperty("servers")[0];
        var pid=row.GetProperty("pid").GetInt32();
        channel.Exiting=true;
        Require(!await channel.ConfirmUpdateIdleAsync(),"Allowed update with an active server");
        channel.Exiting=false;
        var stopping=Invoke("stop",new{prefix="FIX",pid,started=row.GetProperty("started").GetInt64()});
        Require(channel.UpdateBlocker()!=null,"Accepted stop in progress");
        var phases=new HashSet<string>();
        var logSeen=false;
        while(!stopping.IsCompleted){
            await Task.Delay(420);
            var poll=await Invoke("status",new{});
            foreach(var server in poll.GetProperty("servers").EnumerateArray()){
                if(server.TryGetProperty("shutdown",out var progress))phases.Add(progress.GetProperty("phase").GetString()!);
            }
            if(!stopping.IsCompleted&&poll.GetProperty("logs").ToString().Contains("Fixture received stop"))logSeen=true;
        }
        Require((await stopping).GetProperty("servers").GetArrayLength()==0,"Late shutdown retained the fixture");
        Require(phases.Contains("saving")&&phases.Contains("waiting")&&logSeen,"Missing in-flight progress or real output: "+string.Join(",",phases)+" logs="+logSeen);
        Require(File.Exists(Path.Combine(fixture,"SyntheticGame",pid+".events.complete")),"Backup incomplete");
        if(File.Exists(Path.Combine(fixture,"SyntheticGame","HytaleServer.jar"))){
            var commands=File.ReadAllLines(Path.Combine(fixture,"SyntheticGame",pid+".events"));
            Require(commands.Where(line=>line=="backup"||line=="stop").SequenceEqual(new[]{"backup","stop"}),"Missing, repeated or out-of-order Hytale backup and stop");
        }
        channel.Exiting=true;
        Require(await channel.ConfirmUpdateIdleAsync(),"Idle worker did not confirm update");
        channel.Exiting=false;
        Console.WriteLine("PASS update safety refused incomplete status, recovery, profile writes, active servers and jobs; fresh idle status confirmed");
        Console.WriteLine("PASS native status and live server output during both shutdown stages, delayed backup and offline confirmation");
        var active=(await Invoke("start",new{prefix="FIX",profileRevision=revision})).GetProperty("servers")[0];
        var left=active.GetProperty("pid").GetInt32();
        using var game=System.Diagnostics.Process.GetProcessById(left);
        using var console=System.Diagnostics.Process.GetProcessById(channel.worker!.Id);
        var folder=Path.Combine(fixture,"SyntheticGame");
        try{
            channel.LeaveServers();
            await channel.CloseAsync();
            await Task.Delay(1200);
            Require(channel.PausedForRecovery&&!game.HasExited&&!console.HasExited,"Emergency exit lost the console or recovery pause");
            Require(!File.ReadAllLines(Path.Combine(folder,left+".events")).Any(s=>s.Contains("stop")||s.Contains("save")),"Unexpected server command on emergency exit");
        }finally{
            File.WriteAllText(Path.Combine(folder,"exit-"+left+".fixture"),"");
        }
        Require(await Task.Run(()=>game.WaitForExit(5000)&&console.WaitForExit(8000)),"Detached worker failed to release the console");
        Console.WriteLine("PASS emergency exit retained console, paused recovery, no save or stop, released worker after game exit");
        channel.PausedForRecovery=false;
        channel.Exiting=false;
        Clear();
        await channel.gate.WaitAsync();
        var cancelled=Send("start","TEST0");
        Require(channel.Working,"Cancellation target missing");
        cancel.Cancel();
        await cancelled;
        channel.gate.Release();
        Clear();
        Require(channel.worker==null,"Cancelled work launched worker");
        Console.WriteLine("PASS 32 slots, duplicate, overflow, navigation, recovery, exit, unowned Stop, cancellation and cleanup");
    }
}
