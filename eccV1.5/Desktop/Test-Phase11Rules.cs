using System.Diagnostics;
using System.Net.Http;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DiscordChannel
{
    private sealed class Offline : HttpMessageHandler {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token)
            =>throw new InvalidOperationException("No network in the reply fixture.");
    }
    public static async Task Main(string[] args){
        bool restart=args is [_, "--restart"];
        string path=restart?args[0]:args.Single();
        if(Directory.Exists(Path.Combine(path,"Config"))!=restart||!File.Exists(Path.Combine(path,"rules.fixture")))
            throw new Exception("Run via Test-Phase11Rules.ps1 in its isolated fixture.");
        using(var trace=new DesktopTrace(path,true)){
            if(!restart){
                await ExerciseRules(path);
            }else{
                using var reopened=Open(path);
                if(!File.Exists(reopened.ConfigFile()))throw new Exception("Protected settings missing after restart.");
                reopened.Load();
                var rules=reopened.account.settings.replies;
                if(rules.Length!=1000||rules.Select(r=>r.id).Distinct().Count()!=1000||
                   !rules[3].enabled||rules[3].response!="new response"||!rules[^1].ai||
                   rules[^1].response!="offline fallback"||reopened.RenderReply("help","test")!="Edited test")
                    throw new Exception("Process restart lost the saved rules or connected edit.");
                Console.WriteLine("PASS - fresh process reopened 1,000 protected rules including the connected edit and AI fallback.");
            }
        }
        if(!restart)return;
        var lines=Directory.EnumerateFiles(Path.Combine(path,"Logs","Desktop")).SelectMany(File.ReadLines).ToArray();
        if(lines.Length>150||new[]{"DEBUG","ERROR","CONTEXT","PERF"}.Any(level=>!lines.Any(l=>l.Contains("["+level+"]")&&l.Contains("Discord")))||
           lines.Any(l=>l.Contains("fixture-private")||l.Contains("500000000000000005")||l.Contains("rule-1000")))
            throw new Exception("Unexpected journal volume, category or private content.");
        Console.WriteLine($"PASS - {lines.Length} journal lines, four Discord categories and no fixture markers.");
    }
    private static DiscordChannel Open(string path)=>new(path,path,CancellationToken.None,(_,_,_,_,_)=>throw new Exception("No server dispatch."),new Offline());
    private static async Task ExerciseRules(string path){
        const string channel="200000000000000002",role="500000000000000005";
        using var x=Open(path);
        x.Persist(new Account(new Settings(channel,"!",false,[],[],[],[]),"fixture-private-000000000",new()));
        x.Load();
        string response="";
        x.post=value=>response=value;
        await x.Handle("Connect",default,1,0);
        if(!x.connected||x.messages.Count!=1)throw new Exception("Offline worker connection failed.");
        var processId=x.process!.Id;
        var rules=Enumerable.Range(1,1000).Select(i=>new Rule(Guid.NewGuid().ToString(),true,$"rule-{i:D4}","exact",$"answer-{i}",3600,
            embed:new Embed(description:new string('x',4000),thumbnail:"patch"),category:"fixture-private")).ToArray();
        rules[0]=rules[0] with {match="contains",trigger="hello",response="restricted {user}",channelId=channel,roleIds=["400000000000000004",role]};
        rules[1]=rules[1] with {trigger="hello!",response="public fallback"};
        rules[2]=rules[2] with {trigger="hello!",response="later duplicate"};
        rules[3]=rules[3] with {trigger="edited",enabled=false};
        for(int i=994;i<=998;i++)rules[i]=rules[i] with {roleIds=[role]};
        rules[996]=rules[996] with {response="answer-997 {user}"};
        rules[^1]=rules[^1] with {ai=true,response="offline fallback"};
        var settings=x.account.settings with {replies=rules,templates=new(){["help"]="Edited {message}",["start:starting:line:0"]="Starting {GameName}"}};
        var original=x.settingsRevision;
        async Task SaveRules(Settings draft,string revision,bool success=true){
            var before=x.settingsRevision;
            var request=JsonSerializer.SerializeToElement(new {op="Save",replyRules=true,settings=draft,expectedRevision=revision});
            await x.Handle("Save",request,2,0);
            using var doc=JsonDocument.Parse(response);
            if(!x.connected||x.process?.Id!=processId||x.messages.Count!=1||
               success!=(doc.RootElement.GetProperty("error").ValueKind==JsonValueKind.Null)||success!=(x.settingsRevision!=before))
                throw new Exception("Connected rule transaction failed.");
            response="";
        }
        var watch=Stopwatch.StartNew();
        await SaveRules(settings,original);
        var elapsed=watch.ElapsedMilliseconds;
        var bytes=new FileInfo(x.ConfigFile()).Length;
        if(bytes<=4000000||bytes>MaxSettingsBytes)throw new Exception("Expected a large protected file.");
        using(var reopened=Open(path)){
            watch.Restart();
            reopened.Load();
            var reload=watch.ElapsedMilliseconds;
            if(JsonSerializer.Serialize(reopened.account.settings)!=JsonSerializer.Serialize(settings)||
               reopened.RenderReply("help","test")!="Edited test")throw new Exception("Reload changed the rule set or built-ins.");
            JsonElement Variant(int index)=>JsonSerializer.SerializeToElement(new {
                @event="starting",index,fields=new { GameName="Test {GameName}" },readiness="Wait.",aside="Aside."
            });
            if(reopened.RenderVariant("start","original",Variant(0))!="Starting Test {GameName} Wait. Aside."||
               reopened.RenderVariant("start","original",Variant(1))!="original"||
               reopened.RenderReply("online","unchanged")!="unchanged")
                throw new Exception("Rotating reply changed another line or lost context.");
            var exported=JsonSerializer.SerializeToUtf8Bytes(reopened.account.settings.replies);
            var imported=JsonSerializer.Deserialize<Rule[]>(exported)!;
            await SaveRules(settings with {replies=imported},x.settingsRevision);
            if(!JsonSerializer.SerializeToUtf8Bytes(x.account.settings.replies).AsSpan().SequenceEqual(exported))
                throw new Exception("JSON round trip mismatch.");
            Console.WriteLine($"PASS - 1,000 rules, {bytes} protected bytes, connected save {elapsed} ms, reload {reload} ms, JSON round trip.");
        }
        void Invalid(Rule[] replies){
            try{Validate(x.account with {settings=settings with {replies=replies}});}
            catch(InvalidDataException){return;}
            throw new Exception("Invalid rule accepted.");
        }
        Invalid([..rules,rules[0] with {id=Guid.NewGuid().ToString()}]);
        Invalid([rules[0],rules[1] with {id=Guid.Parse(rules[0].id).ToString("N")}]);
        Invalid([rules[0] with {roleIds=[role,role]}]);
        Invalid([rules[0] with {roleIds=["bogus"]}]);
        Invalid([rules[0] with {category=new string('a',65)}]);
        Invalid([rules[0] with {channelId=role}]);
        Invalid([rules[^1] with {response=""}]);
        await SaveRules(settings with {replies=[rules[0],rules[0]]},x.settingsRevision,false);
        await SaveRules(settings with {allowedUsers=[role]},x.settingsRevision,false);
        await SaveRules(settings,original,false);
        async Task CheckPoll(string? text,string kind="reply"){
            var batch=await x.PollWithSettings(channel);
            var actions=batch.GetProperty("actions");
            if(text==null){
                if(actions.GetArrayLength()!=0)throw new Exception("Cooldown changed on edit.");
            }else if(actions.GetArrayLength()!=1||actions[0].GetProperty("text").GetString()!=text||
                actions[0].GetProperty("kind").GetString()!=kind||actions[0].GetProperty("channelId").GetString()!=channel||
                actions[0].GetProperty("embed").GetProperty("thumbnail").GetString()!="patch")
                throw new Exception("Reply order, role or fallback mismatch.");
        }
        watch.Restart();
        await CheckPoll("public fallback");
        var first=watch.ElapsedMilliseconds;
        watch.Restart();
        await CheckPoll("restricted Fixture");
        var cached=watch.ElapsedMilliseconds;
        await CheckPoll("offline fallback","ai");
        var edit=rules.ToArray();
        edit[3]=edit[3] with {enabled=true,response="new response"};
        await SaveRules(settings with {replies=edit},x.settingsRevision);
        await CheckPoll("new response");
        await CheckPoll(null);
        var timings=new List<double>();
        for(int page=0;page<100;page++){
            watch.Restart();
            var batch=await x.PollWithSettings(channel);
            timings.Add(watch.Elapsed.TotalMilliseconds);
            var actions=batch.GetProperty("actions");
            if(batch.GetProperty("messages").GetArrayLength()!=10||actions.GetArrayLength()!=(page==99?3:10))
                throw new Exception($"Unexpected message or reply count on page {page}.");
            int i=page*10+5;
            foreach(var action in actions.EnumerateArray()){
                var expected=i==997?"answer-997 Fixture":$"answer-{i}";
                if(action.GetProperty("text").GetString()!=expected)throw new Exception("Batch order or member mismatch.");
                i++;
            }
        }
        await CheckPoll(null);
        timings.Sort();
        Console.WriteLine($"PASS - 1,000 messages in 100 offline pipe polls. Batch p50 {timings[49]:F2}, p95 {timings[94]:F2}, max {timings[^1]:F2} ms. Missing roles, member identity, per-page reuse and throttling.");
        try{
            await x.Exchange(new {action="Poll",channelId=channel,revision=original});
            throw new Exception("Stale policy accepted.");
        }catch(Notice){}
        Console.WriteLine($"PASS - worker pipe first poll {first} ms, cached poll {cached} ms, roles, order, AI fallback text, connected edit, cooldown and stale policy.");
    }
}
