using System.Text.Json;

namespace Ecc.Desktop;

internal static class DesktopPreferences {internal static bool Recording=>true;}

internal static class MaintenanceFixture
{
    private static int checks;
    private static void Check(bool condition,string label)
    {
        if(!condition)throw new Exception(label);
        checks++;
    }
    private static async Task Denied(Func<Task> action)
    {
        try{await action();}
        catch(InvalidOperationException){checks++;return;}
        throw new Exception("Expected rejection.");
    }
    private static JsonElement Input(object obj)=>JsonSerializer.SerializeToElement(obj);
    private static async Task<MaintenanceView> State(MaintenancePlan plan)=>
        (await plan.HandleAsync("List",default,[],default))!;
    private static string FileName(string path)=>Path.Combine(path,"Config","DesktopMaintenance.json");

    internal static async Task Main(string[] args)
    {
        var root=args.Single();
        if(Directory.Exists(root)||!Path.GetFileName(Path.GetDirectoryName(root)!).StartsWith("phase12-maintenance-"))
            throw new Exception("Use Test-Phase12Maintenance.ps1.");
        Directory.CreateDirectory(root);
        using(var trace=new DesktopTrace(root,true))await Exercise(root);
        var lines=Directory.EnumerateFiles(Path.Combine(root,"Logs","Desktop")).SelectMany(File.ReadLines).ToArray();
        foreach(var level in new[]{"DEBUG","CONTEXT","ERROR","PERF"})
            Check(lines.Any(s=>s.Contains("["+level+"]")&&s.Contains("Maintenance")),"journal "+level);
        Check(!lines.Any(s=>s.Contains("fixture-private")),"private content");
        Check(!Directory.EnumerateFiles(root,"DesktopMaintenance.json",SearchOption.AllDirectories)
            .Any(path=>File.ReadAllText(path).Contains("fixture-private")),"private checkpoint content");
        Console.WriteLine($"PASS - {checks} checks. Two simulated targets, all 22 interrupted claims, scope changes, contention, countdown, cancellation, restart, storage and journal.");
    }

    private static async Task Exercise(string root)
    {
        long now=1_800_000_000_000;
        MaintenanceTarget[] targets=[new("B",new string('B',64),2,102),new("A",new string('A',64),1,101)];
        var all=Input(new{prefix="*",due=now+15_000,minutes=1,update=true,backup=true});
        var calls=new List<string>();
        var home=Path.Combine(root,"full");
        async Task CheckCold(string expected,int done)
        {
            var copy=Path.Combine(root,"copy"+checks);
            Directory.CreateDirectory(Path.GetDirectoryName(FileName(copy))!);
            File.Copy(FileName(home),FileName(copy));
            int repeats=0;
            var cold=new MaintenancePlan(copy,(_,_)=>{repeats++;return Task.FromResult(new MaintenanceResult(true,""));},()=>now);
            await cold.TickAsync(default);
            var review=await State(cold);
            Check(review.status=="Review"&&review.completed==done&&review.step==expected&&cold.HoldAutomation&&!cold.Busy,"interrupted "+expected);
            await Denied(()=>cold.HandleAsync("Schedule",all,targets,default));
            await Denied(()=>cold.HandleAsync("Recover",Input(new{id="stale"}),[],default));
            await cold.HandleAsync("Recover",Input(new{review.id}),[],default);
            await cold.TickAsync(default);
            Check(repeats==0&&(await State(cold)).status=="Recovered"&&!cold.HoldAutomation,"cold replay");
        }

        var plan=new MaintenancePlan(home,async (step,_)=>{
            await CheckCold(step.Kind,calls.Count);
            calls.Add(step.Kind+step.Prefix);
            int offset=step.Kind is "Joinable" or "Complete"?10:0;
            var identity=targets.Single(t=>t.Prefix==step.Prefix);
            Check(step.Pid==identity.Pid+offset&&step.Started==identity.Started+offset&&step.Revision==identity.Revision,"bound process");
            return new(true,"fixture-private",step.Pid+10,step.Started+10);
        },()=>now);
        await Denied(()=>plan.HandleAsync("Schedule",all,[],default));
        await Denied(()=>plan.HandleAsync("Schedule",all,[targets[0],targets[0]],default));
        await Denied(()=>plan.HandleAsync("Schedule",Input(new{prefix="B",due=now,minutes=0}),targets,default));
        await Denied(()=>plan.HandleAsync("Schedule",Input(new{prefix="A",due=now,minutes=1,discord=1}),targets,default));
        var scheduled=await plan.HandleAsync("Schedule",all,targets,default);
        Check(scheduled is {status:"Scheduled",total:22}&&!plan.Busy,"scheduled");
        await CheckCold("Preflight",0);
        await plan.TickAsync(default);
        Check(calls.Count==0,"early dispatch");
        now+=15_000;
        for(int i=0;i<22;i++){
            if(i==6){
                Check((await State(plan)).status=="Countdown","countdown");
                await CheckCold("Countdown",6);
                now+=59_999;
                await plan.TickAsync(default);
                Check(calls.Count==6,"countdown fence");
                now++;
            }
            await plan.TickAsync(default);
            Check(calls.Count==i+1,"step "+i+" "+(await State(plan)).message);
        }
        var expected=new[]{"Preflight","Announce","Notice","Save","Stop","Backup","Update","Verify","Start","Joinable","Complete"};
        Check(calls.SequenceEqual(expected.SelectMany(k=>new[]{k+"A",k+"B"})),"order");
        Check((await State(plan)).status=="Completed"&&!plan.Busy,"completed");
        var reopened=new MaintenancePlan(home,(_,_)=>throw new Exception("replay"),()=>now);
        await reopened.TickAsync(default);
        Check((await State(reopened)).status=="Completed","completed reopens");

        JsonElement Single()=>Input(new{prefix="A",due=now,minutes=1,discord=false,players=false});
        foreach(var stopAt in new[]{"Scheduled","Preflight","Countdown","Stop","Verify","Backup","Update","Start","Joinable"}){
            var entered=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var release=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            int actions=0;
            var paused=new MaintenancePlan(Path.Combine(root,"cancel"+stopAt),async (step,token)=>{
                actions++;
                if(step.Kind==stopAt){
                    entered.SetResult();
                    if(stopAt is "Joinable" or "Update" or "Backup")await Task.Delay(Timeout.Infinite,token);
                    else await release.Task;
                }
                return new(true,"ok",11,111);
            },()=>now);
            bool optional=stopAt is "Update" or "Backup";
            var input=Input(new{prefix="A",due=now,minutes=1,discord=false,players=false,update=stopAt=="Update",backup=stopAt=="Backup"});
            var job=(await paused.HandleAsync("Schedule",input,targets,default))!;
            Check(job.total==(optional?7:6)&&job.targets.SequenceEqual(["A"]),"options");
            var id=Input(new{job.id});
            if(stopAt=="Countdown")await paused.TickAsync(default);
            if(stopAt is "Scheduled" or "Countdown"){
                await paused.HandleAsync("Cancel",id,[],default);
            }else{
                for(int i=0;i<6&&(await State(paused)).step!=stopAt;i++){
                    now+=60_000;
                    await paused.TickAsync(default);
                }
                var tick=paused.TickAsync(default);
                await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
                await paused.TickAsync(default);
                Check(paused.Executing&&paused.Busy,"busy");
                Check((await paused.HandleAsync("Cancel",id,[],default))!.status=="Cancelling","cancel pending");
                release.SetResult();
                await tick.WaitAsync(TimeSpan.FromSeconds(3));
            }
            int before=actions;
            now+=120_000;
            await paused.TickAsync(default);
            var expectedState=stopAt is "Scheduled" or "Countdown" or "Preflight"?"Cancelled":"Review";
            Check(before==actions&&(await State(paused)).status==expectedState,"cancel "+stopAt);
        }
        foreach(var change in new[]{"added","replaced","after countdown","before stop","during claim","cancel claim"}){
            int callsMade=0;
            var inventory=targets;
            var access=MaintenanceReadiness.Ready;
            var entered=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var release=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var scope=new MaintenancePlan(Path.Combine(root,change),(_,_)=>{
                callsMade++;
                return Task.FromResult(new MaintenanceResult(true,"ok"));
            },()=>now,()=>access,async (_,prefix)=>{
                Check(prefix=="*","host check");
                if(change=="during claim")access=MaintenanceReadiness.Conflict;
                if(change=="cancel claim"){entered.SetResult();await release.Task;}
                return inventory;
            });
            var job=await scope.HandleAsync("Schedule",Input(new{prefix="*",due=now,minutes=1,discord=false,players=false}),targets,default);
            int before=change switch{"after countdown"=>2,"before stop"=>4,_=>0};
            for(int j=0;j<before;j++){await scope.TickAsync(default);now+=60_000;}
            if(change=="added")inventory=[..targets,targets[0] with {Prefix="NEW",Pid=17}];
            else if(change=="replaced")inventory=[targets[0] with {Started=555},targets[1]];
            else if(before>0)inventory=[targets[1]];
            var task=scope.TickAsync(default);
            if(change=="cancel claim"){
                await entered.Task.WaitAsync(TimeSpan.FromSeconds(3));
                await scope.HandleAsync("Cancel",Input(new{job!.id}),[],default);
                release.SetResult();
            }
            await task.WaitAsync(TimeSpan.FromSeconds(3));
            await scope.TickAsync(default);
            Check(callsMade==before&&!scope.Busy&&(await State(scope)).status==(change=="cancel claim"?"Cancelled":"Review"),change);
        }
        foreach(var cause in new[]{"worker loss","delayed restart","busy timeout","short wait","between steps"}){
            int dispatches=0;
            var access=MaintenanceReadiness.Ready;
            var gated=new MaintenancePlan(Path.Combine(root,cause),(_,_)=>{
                dispatches++;
                return Task.FromResult(new MaintenanceResult(true,"ok"));
            },()=>now,()=>access);
            Check(gated.HoldAutomation,"startup gate");
            await gated.HandleAsync("Schedule",Single(),targets,default);
            if(cause is "worker loss" or "between steps")await gated.TickAsync(default);
            access=cause switch{"worker loss"=>MaintenanceReadiness.Unavailable,"delayed restart"=>MaintenanceReadiness.Conflict,
                "between steps"=>MaintenanceReadiness.Ready,_=>MaintenanceReadiness.Wait};
            if(cause=="between steps"){now+=60_000;await gated.TickAsync(default);now+=300_001;}
            await gated.TickAsync(default);
            if(cause=="busy timeout"){now+=300_001;await gated.TickAsync(default);}
            if(cause=="short wait"){
                Check(dispatches==0&&gated.Busy,"yield to active worker");
                access=MaintenanceReadiness.Ready;
                await gated.TickAsync(default);
                Check(dispatches==1&&(await State(gated)).status=="Countdown","resume after brief wait");
            }else{
                int count=cause switch{"between steps"=>2,"worker loss"=>1,_=>0};
                Check(dispatches==count&&gated.HoldAutomation&&!gated.Busy&&(await State(gated)).status=="Review",cause);
            }
        }
        foreach(var failure in new[]{"refused","exception","identity","overdue","storage","receipt"}){
            int actions=0;
            string dir=Path.Combine(root,failure);
            var broken=new MaintenancePlan(dir,(step,_)=>{
                actions++;
                if(failure=="exception")throw new Exception("fixture-private");
                if(failure=="receipt")File.WriteAllText(FileName(dir),"external");
                return Task.FromResult(new MaintenanceResult(failure!="refused","fixture-private"));
            },()=>now);
            await broken.HandleAsync("Schedule",Single(),targets,default);
            if(failure=="overdue")now+=300_001;
            if(failure=="storage")File.WriteAllText(FileName(dir),"external");
            for(int i=0;i<8;i++){await broken.TickAsync(default);now+=60_000;}
            int wanted=failure switch{"identity"=>5,"overdue" or "storage"=>0,_=>1};
            Check(actions==wanted&&(await State(broken)).status=="Review","failure "+failure);
            if(failure is "storage" or "receipt")Check(File.ReadAllText(FileName(dir))=="external","preserved external file");
        }
    }
}
