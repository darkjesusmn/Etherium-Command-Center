using System.Text.Json;
using System.Net.Http;
namespace Ecc.Desktop;
internal sealed partial class DiscordChannel
{
    private sealed class Labels:HttpMessageHandler{
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken cancel){
            var hook=request.RequestUri!.AbsolutePath.StartsWith("/api/webhooks/");
            if(hook!=(request.Headers.Authorization==null))throw new Exception("Wrong channel credentials");
            const string id="123456789012345678";
            return Task.FromResult(new HttpResponseMessage(System.Net.HttpStatusCode.OK){
                Content=new StringContent(hook?JsonSerializer.Serialize(new {channel_id=id}):JsonSerializer.Serialize(new {id,name="server-news"}))
            });
        }
    }
    public static async Task Main(string[] args){
        var path=args.Single();
        var config=Directory.CreateDirectory(Path.Combine(path,"Config")).FullName;
        var source=Path.Combine(config,"Settings.json");
        var target=Path.Combine(config,"DesktopDiscord.dat");
        if(File.Exists(target)||File.Exists(source))throw new Exception("Fixture must be empty");
        DiscordChannel Open()=>new(path,path,CancellationToken.None,(_,_,_,_,_)=>throw new Exception("No commands allowed"),new Labels());
        const string secret="synthetic-secret-for-fixture",channel="123456789012345678",url="https://discord.com/api/webhooks/123456789012345678/fixture-fake-hook-value";
        File.WriteAllText(Path.Combine(path,"Profiles","fixture.json"),"{\"Prefix\":\"MCSV\"}");
        var classic=JsonSerializer.Serialize(new {botToken=secret,MonitorChannelID=channel,WebhookURL=url,CommandPrefix="?"});
        File.WriteAllText(source,classic);
        using var x=Open();
        x.Load();
        var a=x.account;
        if(a.token!=secret||a.webhook!=url||!a.settings.connectOnStartup||a.settings.commandPrefix!="?"||a.settings.commandsEnabled||File.ReadAllText(source)!=classic||File.ReadAllText(target).Contains(secret))throw new Exception("Import mismatch");
        var events=JsonSerializer.SerializeToElement(new[]{new {prefix="MCSV",profileRevision=a.revisions["MCSV"],text="test"}});
        x.RouteEvents(events);
        if(x.outbox.Single().channel!="webhook")throw new Exception("Fallback mismatch");
        x.outbox.Clear();
        var edited=a.settings with {templates=new(){["Joinable"]="{prefix} ready",["received_status"]="{requester} · {command}",["help"]="Guide · {message}"}};
        x.SaveReplyRules(JsonSerializer.SerializeToElement(new {replyRules=true,settings=edited}));
        using(var reopened=Open()){
            reopened.Load();
            reopened.RouteEvents(JsonSerializer.SerializeToElement(new[]{new {prefix="MCSV",kind="Joinable",profileRevision=a.revisions["MCSV"],text="default"}}));
            if(reopened.outbox.Single().text!="MCSV ready"||
               reopened.RenderReply("received_status","default","MCSV","status","Alice")!="Alice · status"||
               reopened.RenderReply("help","{prefix}")!="Guide · {prefix}"||
               reopened.RenderReply("stop","original")!="original"||reopened.account.token!=secret)throw new Exception("Built-in template persistence or substitution failed");
        }
        x.SaveReplyRules(JsonSerializer.SerializeToElement(new {replyRules=true,settings=a.settings}));
        if(x.RenderReply("help","default")!="default")throw new Exception("Built-in reset failed");
        Console.WriteLine("PASS - Built-in replies saved, reloaded, routed, rendered and reset.");
        x.connected=true;
        using(var client=new HttpClient(new Labels()))await x.ResolveChannelNames(a,x.session,client);
        if(x.webhookChannelId!=channel||x.channelNames[channel]!="server-news")throw new Exception("Channel lookup mismatch");
        Console.WriteLine("PASS - Bot and webhook destination lookup with synthetic transport.");
        x.RouteEvents(events);
        if(x.outbox.Single().channel!=channel)throw new Exception("Duplicate delivery");
        File.WriteAllText(source,JsonSerializer.Serialize(new {BotEnabled=false,BotToken=secret,MonitorChannelId=channel,WebhookUrl=url}));
        using var y=Open();
        y.Load();
        if(!y.account.settings.connectOnStartup||y.account.token!=secret)throw new Exception("Existing account replaced");
        File.Move(target,target+".fixture");
        using var z=Open();
        z.Load();
        z.RouteEvents(events);
        if(z.account.token!=secret||z.account.settings.connectOnStartup||z.outbox.Count!=0)throw new Exception("Disabled import mismatch");
        File.Move(target,target+".disabled");
        File.WriteAllText(source,"{");
        using var invalid=Open();
        invalid.Load();
        if(File.Exists(target)||invalid.account.settings.connectOnStartup)throw new Exception("Invalid account imported");
        Console.WriteLine("PASS - Classic migration, DPAPI reload, route selection, disabled bot and malformed settings.");
        File.WriteAllText(source,JsonSerializer.Serialize(new {BotToken="ECC-SYNTHETIC-ONLY-000000",MonitorChannelId="200000000000000002"}));
        using var fixture=Open();
        var updates=new List<string>();
        fixture.post=updates.Add;
        fixture.Load();
        var overrides=new Dictionary<string,string>();
        foreach(var key in new[]{"online","offline","start","restart","stop","save","status","error","players"}.Concat(verbs.Select(v=>"received_"+v))){
            await fixture.Handle("Variants",JsonSerializer.SerializeToElement(new {key,game="Minecraft"}),4,0);
            using var catalog=JsonDocument.Parse(updates.Last());
            var sets=catalog.RootElement.GetProperty("result").GetProperty("variants");
            if(sets.GetArrayLength()!=(key=="players"?2:1))throw new Exception("Missing pool "+key);
            foreach(var set in sets.EnumerateArray()){
                var tag=key+":"+set.GetProperty("event").GetString()+":";
                var lines=set.GetProperty("lines");
                if(lines.GetArrayLength()<1)throw new Exception("Missing lines "+key);
                for(int i=0;i<lines.GetArrayLength();i++)
                    overrides[tag+"line:"+i]=key=="online"?"[ON SHIFT] Edited {AppName}":"Edited {GameName}";
                foreach(var pool in set.GetProperty("asides").EnumerateObject())
                    for(int i=0;i<pool.Value.GetArrayLength();i++)overrides[tag+pool.Name+":"+i]="Edited aside";
            }
        }
        fixture.SaveReplyRules(JsonSerializer.SerializeToElement(new {replyRules=true,settings=fixture.account.settings with {templates=overrides}}));
        var parts=JsonSerializer.SerializeToElement(new {index=0,@event="starting",facts="Original",readiness="Wait.",aside="Original aside",pool="StartLead",asideIndex=0,fields=new {GameName="Example"}});
        if(fixture.RenderVariant("start","Original",parts)!="Edited Example Wait. Edited aside")throw new Exception("Edited lifecycle and readiness mismatch");
        await fixture.Handle("Get",default,1,0);
        await fixture.Handle("Connect",default,2,0);
        if(!fixture.messages.Any(m=>m.GetProperty("text").GetString()=="[ON SHIFT] Edited Etherium Command Center Edited aside"))throw new Exception("Edited greeting missing "+fixture.status+" "+string.Join(",",fixture.messages.Select(m=>m.GetProperty("text").GetString()).Where(t=>t!.StartsWith("[ON SHIFT]"))));
        fixture.SaveReplyRules(JsonSerializer.SerializeToElement(new {replyRules=true,settings=fixture.account.settings with {templates=null}}));
        Console.WriteLine($"PASS - {overrides.Count} rotating entries, token substitution, readiness, real shift rendering with synthetic transport, and reset.");
        int Count(string tag)=>fixture.messages.Count(m=>m.GetProperty("text").GetString()!.StartsWith(tag));
        if(!fixture.connected||Count("[ON SHIFT]")!=1)throw new Exception("On shift missing or duplicated: "+fixture.status);
        foreach(var tag in new[]{"[STARTING]","[JOINABLE]","[STOPPED]"}){
            fixture.RouteEvents(JsonSerializer.SerializeToElement(new[]{new {prefix="MCSV",profileRevision=fixture.account.revisions["MCSV"],text=tag}}));
            await fixture.Handle("Outbox",default,0,0);
            if(Count(tag)!=1||!updates.Last().Contains(tag))throw new Exception("Missing delta "+tag);
        }
        await fixture.DrainAsync();
        await fixture.DrainAsync();
        if(Count("[OFF SHIFT]")!=1||!updates.Last().Contains("[OFF SHIFT]"))throw new Exception("Failed to drain off shift");
        using var manual=Open();
        manual.post=updates.Add;
        await manual.Handle("Get",default,1,0);
        await manual.Handle("Disconnect",default,2,0);
        if(manual.connected||!updates.Last().Contains("[OFF SHIFT]"))throw new Exception("Manual disconnect announcement missing");
        using var muted=Open();
        muted.post=updates.Add;
        muted.Load();
        muted.account=muted.account with {settings=muted.account.settings with {channels=[new Route(muted.account.settings.channelId,notices:false)]}};
        await muted.Handle("Get",default,1,0);
        if(!muted.connected)throw new Exception("Muted fixture did not connect");
        await muted.DrainAsync();
        if(muted.messages.Any(m=>m.GetProperty("own").GetBoolean()))throw new Exception("Muted primary channel received an announcement");
        Console.WriteLine("PASS - On/off shift, manual disconnect, shutdown drain, starting, joinable and stopped with synthetic transport.");
    }
}
