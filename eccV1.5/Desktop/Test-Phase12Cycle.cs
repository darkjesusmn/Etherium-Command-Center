using System.Text.Json;
namespace Ecc.Desktop;

internal sealed partial class DiscordChannel
{
    internal static DiscordChannel OfflineNotices(string fixture,string revision,CancellationToken token)
    {
        // Use the production route selector, embed and reply handling. The only worker
        // available to this channel is a local recorder with no HTTP or bot credentials.
        const string allowed="100000000000000001",other="100000000000000002";
        string dir=Directory.CreateDirectory(Path.Combine(fixture,"Desktop")).FullName;
        File.WriteAllText(Path.Combine(dir,"DiscordBridge.ps1"),"""
            $n=0
            while($line=[Console]::ReadLine()){
                $request=$line|ConvertFrom-Json
                if($request.action -ne 'Send'){exit 1}
                [IO.File]::AppendAllText((Join-Path $PSScriptRoot 'notices.jsonl'),$line+[Environment]::NewLine)
                $n++
                [Console]::WriteLine((@{ok=$true;message=@{id=[string]$n;channelId=$request.channelId}}|ConvertTo-Json -Compress))
            }
            """);
        Route[] routes=[new(allowed,notices:true,prefixes:["FIX"]),new(other,notices:true,prefixes:["OTHER"])];
        return new DiscordChannel(fixture,fixture,token,(_,_,_,_,_)=>throw new InvalidOperationException(),null){
            account=new(new Settings(allowed,"!",false,[],[],["FIX"],[],routes),"",new(){{"FIX",revision}}),
            connected=true
        };
    }
}

internal sealed partial class ServerChannel
{
    // Test-ServerQueue.ps1 -Maintenance supplies a fresh local fixture with its own console and log.
    static async Task VerifyCycle(string source,string fixture)
    {
        static void Require(bool valid,string message){
            if(!valid)throw new InvalidOperationException(message);
        }
        using var cancel=new CancellationTokenSource(TimeSpan.FromSeconds(80));
        using var trace=new DesktopTrace(fixture,true);
        using var channel=new ServerChannel(source,fixture,cancel.Token);
        var game=Path.Combine(fixture,"SyntheticGame");
        var bytes=File.ReadAllBytes(Path.Combine(fixture,"Profiles","Console_Fixture.json"));
        var revision=Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        int id=0;
        async Task<JsonElement> Invoke(string action,object payload){
            JsonElement result=default;
            await channel.DispatchManual("server."+action,JsonSerializer.SerializeToElement(new{requestId=++id,profile=payload}),
                channel.page,json=>result=JsonSerializer.Deserialize<JsonElement>(json));
            Require(result.GetProperty("ok").GetBoolean(),result.ToString());
            return result.GetProperty("servers");
        }
        var first=(await Invoke("start",new{prefix="FIX",profileRevision=revision}))[0];
        var pid=first.GetProperty("pid").GetInt32();
        var started=first.GetProperty("started").GetInt64();
        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        channel.discord=DiscordChannel.OfflineNotices(fixture,revision,cancel.Token);
        channel.maintenance=new MaintenancePlan(fixture,channel.MaintenanceAction,()=>now,
            channel.CheckMaintenanceAccess,channel.MaintenanceTargets);
        var input=JsonSerializer.SerializeToElement(new{prefix="FIX",due=now,minutes=1,players=true,
            discord=true,backup=false,update=false,targets=new[]{new{prefix="FIX",revision,pid,started}}});
        var plan=await channel.ChangeMaintenance("Schedule",input,channel.page);
        bool countdown=false;
        for(int i=0;i<20&&plan?.status!="Completed";i++){
            Require(channel.Working&&!channel.CanLeaveServers,"Maintenance allowed an unsafe detach");
            if(plan?.status=="Countdown"){
                Require(!countdown&&!File.ReadAllLines(Path.Combine(game,pid+".events")).Contains("stop")&&
                    File.ReadAllLines(Path.Combine(fixture,"Desktop","notices.jsonl")).Length==1,"Countdown order");
                countdown=true;
                now=plan.waitUntil;
            }
            await channel.maintenance.TickAsync(cancel.Token);
            plan=await channel.ChangeMaintenance("List",input,channel.page);
            Console.WriteLine($"{plan?.status} {plan?.completed}/{plan?.total} {plan?.message}");
            Require(plan?.status!="Review","Unexpected maintenance interruption");
        }
        Require(countdown&&plan?.status=="Completed"&&!channel.Working&&channel.CanLeaveServers,"Did not settle");
        var lines=File.ReadAllLines(Path.Combine(game,pid+".events"));
        Require(lines.Count(s=>s.Contains("Scheduled maintenance"))==1&&lines.Count(s=>s=="save-all")==1&&
            lines.Count(s=>s=="stop")==1&&lines[^1]=="stop","Expected a single player message, save and stop");
        Require(File.Exists(Path.Combine(game,pid+".events.complete")),"Stopped before delayed backup");
        var replacement=(await Invoke("status",new{}))[0];
        var nextPid=replacement.GetProperty("pid").GetInt32();
        var nextStarted=replacement.GetProperty("started").GetInt64();
        Require(nextPid!=pid&&nextStarted>started&&replacement.GetProperty("joinable").GetBoolean(),"Replacement not ready");
        Require(Directory.GetFiles(game,"*.events").Length==2,"Unexpected launch count");
        var notices=File.ReadLines(Path.Combine(fixture,"Desktop","notices.jsonl"))
            .Select(line=>JsonSerializer.Deserialize<JsonElement>(line)).ToArray();
        Require(notices.Length==2&&notices.All(r=>r.GetProperty("channelId").GetString()=="100000000000000001")&&
            notices[0].GetProperty("embed").GetProperty("description").GetString()!.Contains("log out")&&
            notices[1].GetProperty("embed").GetProperty("description").GetString()!.Contains("ready to join"),
            "Unexpected route, duplicate notice or out-of-order embed");
        string? approvedId=null;
        if(Environment.GetEnvironmentVariable("ECC_TEST_AGENT_CYCLE")=="1"){
            using var process=System.Diagnostics.Process.GetProcessById(nextPid);
            int calls=0;
            Task<string> Ask(string prompt,CancellationToken token){
                token.ThrowIfCancellationRequested();
                Require(prompt.Contains("\"prefix\":\"FIX\"")&&!prompt.Contains(fixture),"Unexpected provider scope");
                calls++;
                return Task.FromResult("STOP");
            }
            async Task<JsonElement> Tool(string op,string expected,string key=""){
                var result=JsonSerializer.SerializeToElement(await channel.AgentTool("local","FIX",op,key,Ask));
                Require(result.GetProperty("status").GetString()==expected,$"{op} expected {expected}, got {result}");
                return result;
            }
            async Task Denied(string op,string key){
                try{await channel.AgentTool("local","FIX",op,key,Ask);}
                catch(InvalidDataException){return;}
                throw new InvalidOperationException($"Unexpectedly allowed {op}");
            }
            async Task<string> Review(){
                var result=await Tool("ReviewStop","pending",Guid.NewGuid().ToString("N"));
                Require(result.GetProperty("pid").GetInt32()==nextPid&&result.GetProperty("started").GetInt64()==nextStarted,
                    "Agent targeted the wrong launch");
                return result.GetProperty("id").GetString()!;
            }
            channel.GrantTools("local","FIX","Administrator",false);
            async Task<JsonElement> Admin(string op,string kind,string id="",string response="PROPOSE"){
                return JsonSerializer.SerializeToElement(await channel.AdminTask("local","FIX",op,kind,id,
                    kind=="DiscordNotice"?"123456789012345678":"",(summary,ct)=>{
                        Require(!summary.Contains("123456789012345678")&&!summary.Contains(fixture),"Destination disclosed");
                        return Task.FromResult(response);
                    }));
            }
            Require((await Admin("ReviewTask","EnableAutoRestart","","PROPOSE extra")).GetProperty("status").GetString()=="hold","Unexpected proposal");
            foreach(var kind in new[]{"EnableAutoRestart","DisableAutoRestart","ScheduleRestart","DiscordNotice"}){
                var draft=await Admin("ReviewTask",kind);
                var rid=draft.GetProperty("id").GetString()!;
                var receipt=await Admin(kind=="DiscordNotice"?"DismissTask":"ApproveTask","",rid);
                Require(receipt.GetProperty("status").GetString()==(kind=="DiscordNotice"?"cancelled":"authorized"),"Task authorization");
                try{await Admin("ApproveTask","",rid);throw new Exception("Replayed authorization");}catch(InvalidDataException){}
            }
            channel.GrantTools("local","FIX","Assistant",true);
            foreach(var tool in new[]{"Config Editor","Profile Editor","Server Commands","Operations","Discord","Server Manager"}){
                var review=await channel.ReviewAction("local","FIX",tool,(summary,ct)=>{
                    Require(summary.Contains(tool)&&!summary.Contains(fixture)&&!summary.Contains("logReview"),"Unscoped management review");
                    return Task.FromResult("STOP");
                });
                Require(JsonSerializer.SerializeToElement(review).GetProperty("status").GetString()=="analyzed"&&!process.HasExited,"Advice executed as command");
            }
            var snapshot=(await Tool("Inspect","observed")).GetProperty("snapshot");
            Require(snapshot.GetProperty("prefix").GetString()=="FIX"&&snapshot.GetProperty("state").GetString()=="joinable",
                "Incorrect agent observation");
            var cancelled=await Review();
            await Tool("CancelStop","cancelled",cancelled);
            await Denied("ApproveStop",cancelled);
            var revoked=await Review();
            channel.DisableTools();
            await Denied("Inspect","");
            channel.GrantTools("local","FIX","Assistant",true);
            await Denied("ApproveStop",revoked);
            approvedId=await Review();
            Require(!process.HasExited&&calls==3,"Approval bypass or unexpected provider call");
            await Tool("ApproveStop","confirmed",approvedId);
            await process.WaitForExitAsync(cancel.Token);
            await Denied("ApproveStop",approvedId);
            Require((await Invoke("status",new{})).GetArrayLength()==0&&calls==3,"Agent stop did not settle");
            var events=File.ReadAllLines(Path.Combine(game,nextPid+".events"));
            Require(events.Count(s=>s=="stop")==1&&events[^1]=="stop","Expected exactly one graceful agent stop");
            channel.GrantTools("local","FIX","Administrator",false,false,true);
            Task<string> FileAsk(string prompt,CancellationToken ct){
                Require(!prompt.Contains(fixture)&&!prompt.Contains("FIX")&&!prompt.Contains(revision),"Leaked file scope");
                return Task.FromResult("PROPOSE");
            }
            var fileKey=Guid.NewGuid().ToString();
            try{
                await channel.AdminTask("local","FIX","ReviewTask","EnablePvp","",fileKey,FileAsk,revision);
                throw new Exception("Sixth proposal bypassed the session rate limit");
            }catch(InvalidDataException ex) when(ex.Message.StartsWith("Wait a minute")){}
            // Simulate a minute passing in the disposable fixture only.
            channel.taskAttempts.Clear();
            var fileRequest=JsonSerializer.SerializeToElement(await channel.AdminTask("local","FIX","ReviewTask","EnablePvp","",fileKey,FileAsk,revision));
            var authorized=JsonSerializer.SerializeToElement(await channel.AdminTask("local","FIX","ApproveTask","",fileRequest.GetProperty("id").GetString()!,"",FileAsk));
            Require(authorized.GetProperty("destination").ValueEquals(fileKey)&&authorized.GetProperty("revision").ValueEquals(revision),"File target changed");
            try{
                await channel.AdminTask("local","FIX","ReviewTask","EnableMod","",fileKey,FileAsk,revision);
                throw new Exception("Allowed workshop edit on Minecraft");
            }catch(MaintenanceRefusal){}
            Console.WriteLine("PASS offline Minecraft file approval, private target, mismatched Workshop request denied");
        }else Require((await Invoke("stop",new{prefix="FIX",pid=nextPid,started=nextStarted})).GetArrayLength()==0,"Final exit");
        await channel.CloseAsync();
        if(approvedId!=null){
            trace.Dispose();
            var audit=Directory.GetFiles(Path.Combine(fixture,"Logs","Desktop"),"Desktop-*.log")
                .SelectMany(path=>File.ReadLines(path)).Where(s=>s.Contains("Agent delegation | DesktopOwner/local/Assistant [FIX]")).ToArray();
            foreach(var level in new[]{"DEBUG","CONTEXT","PERF"})
                Require(audit.Any(s=>s.Contains($"[{level}]")&&s.Contains($"finish Stop {approvedId} confirmed")),"Missing "+level+" agent receipt");
            Require(audit.Any(s=>s.Contains("[ERROR]")&&s.Contains("approve Stop")&&s.Contains("unknown")),"Missing refused approval audit");
            Console.WriteLine("PASS scoped observation, offline stop reviews, cancellation, revocation, one approved fixture exit and audit");
        }
        Console.WriteLine("PASS native maintenance cycle, two offline Discord embeds, player notice, accelerated countdown, save, delayed backup, new ready process and exit");
    }
}
