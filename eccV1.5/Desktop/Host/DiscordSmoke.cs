using System.Text;
using System.Net.Http;
namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private sealed class DiscordAiFixture:HttpMessageHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token){
            var json=await request.Content!.ReadAsStringAsync(token);
            if(json.Contains("ask again"))throw new HttpRequestException();
            if(json.Contains("SYNTHETIC")||json.Contains("desktop chat")||json.Contains("!FIX"))
                throw new InvalidDataException();
            var payload=request.RequestUri!.AbsolutePath switch {
                "/api/show"=>"""{"model_info":{"architecture":"fixture"}}""",
                "/api/chat" when json.Contains("ask")=>"""{"message":{"content":"Local fixture response"}}""",
                _=>throw new InvalidDataException()
            };
            return new HttpResponseMessage{Content=new StringContent(payload,Encoding.UTF8,"application/json")};
        }
    }
    private void PrepareDiscordFixture(DirectoryInfo fixture){
        var tools=Path.Combine(root,"Tools","DiscordFixture.ps1");
        if(!File.Exists(tools)){
            if(File.Exists(Path.Combine(root,"Tools","ServerControlFixture.cs")))throw new InvalidDataException("Offline Discord fixture is required.");
            return;
        }
        var modules=fixture.CreateSubdirectory("Modules").FullName;
        var desktop=fixture.CreateSubdirectory("Desktop").FullName;
        File.Copy(Path.Combine(root,"Desktop","DiscordBridge.ps1"),Path.Combine(desktop,"DiscordBridge.ps1"));
        var source=File.ReadAllText(Path.Combine(root,"Modules","DiscordListener.psm1"));
        int first=source.IndexOf("function _DiscordRequest {",StringComparison.Ordinal);
        int last=source.IndexOf("function _SendBotMessage {",StringComparison.Ordinal);
        if(first<0||last<=first)throw new InvalidDataException();
        File.WriteAllText(Path.Combine(modules,"DiscordListener.psm1"),
            source[..first]+File.ReadAllText(tools)+"\n"+source[last..],Encoding.UTF8);
    }

    private async Task CheckDiscord(DirectoryInfo fixture,string folder,CancellationToken token){
        // Fixture assertions must not be mistaken for delivery to real Discord.
        const string area="Discord fixture";
        var timer=System.Diagnostics.Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG",area,"Beginning offline bridge checks with the synthetic Discord and AI transports.");
        try{
            await CheckDiscordRoutes(fixture,folder,token);
            DesktopTrace.Log("CONTEXT",area,"The isolated bot and reply fixtures completed, including route migration and rollback.");
        }catch(OperationCanceledException) when(token.IsCancellationRequested){
            DesktopTrace.Log("CONTEXT",area,"Offline Discord verification was cancelled. No real delivery was attempted.");
            throw;
        }catch{
            DesktopTrace.Log("ERROR",area,"Offline Discord verification stopped before all assertions passed. Check the failing fixture assertion and the last channel route before rerunning with fresh test data.");
            throw;
        }finally{DesktopTrace.Log("PERF",area,"Duration of the simulated multi-channel Discord checks",timer.Elapsed.TotalMilliseconds);}
    }
    private async Task CheckDiscordRoutes(DirectoryInfo fixture,string folder,CancellationToken token){
        if(!File.Exists(Path.Combine(fixture.FullName,"Desktop","DiscordBridge.ps1")))return;
        var core=view.CoreWebView2;
        await core.ExecuteScriptAsync("discordNav.click()");
        await WaitForPage("!!discordState && !!discordPage.querySelector('.edc-tabs')",token);
        await core.ExecuteScriptAsync("""
            window.botCheck=''
            window.discordRequest('Save',{token:'ECC-SYNTHETIC-ONLY-000000',settings:{
              channelId:'200000000000000002',commandPrefix:'!',commandsEnabled:true,
              allowedUsers:['300000000000000003'],prefixes:['FIX'],allowedCommands:['start','stop'],
              channels:[{id:'200000000000000002',name:'Lobby',commands:true,replies:true},
                {id:'200000000000000007',name:'Help',commands:false,replies:true,notices:true,prefixes:['FIX']}],
              aiModel:'fixture',replies:[
                {id:crypto.randomUUID(),trigger:'hello',match:'exact',enabled:true,response:'Hello {user}',cooldown:15,
                  channelId:'200000000000000002',embed:{title:'Welcome {user}',color:'#0088FF',thumbnail:'patch',
                    fields:[{name:'Room',value:'{channel}',inline:true}]}},
                {id:crypto.randomUUID(),trigger:'ask',match:'exact',enabled:true,response:'Fallback',cooldown:15,
                  channelId:'200000000000000007',ai:true},
                {id:crypto.randomUUID(),trigger:'ask again',match:'exact',enabled:true,response:'Saved fallback',cooldown:15,
                  channelId:'200000000000000007',ai:true}]
            }}).then(s=>window.botCheck=s.hasToken?'saved':'missing').catch(e=>window.botCheck=e.message)
            """);
        await WaitForPage("!!window.botCheck",token);
        if(await core.ExecuteScriptAsync("botCheck==='saved' && !JSON.stringify(discordState).includes('SYNTHETIC')")!="true" ||
            Encoding.UTF8.GetString(File.ReadAllBytes(Path.Combine(fixture.FullName,"Config","DesktopDiscord.dat"))).Contains("SYNTHETIC"))
            throw new InvalidOperationException("Discord local settings check failed: "+await core.ExecuteScriptAsync("botCheck"));
        await WaitForPage("discordPage.querySelector('.edc-connection')?.disabled===false",token);
        await core.ExecuteScriptAsync("discordPage.querySelector('.edc-connection').click()");
        await WaitForPage("discordState.connected||discordState.status!=='Disconnected'",token);
        if(await core.ExecuteScriptAsync("discordState.connected")!="true")
            throw new InvalidOperationException("Discord fixture connection failed: "+await core.ExecuteScriptAsync("discordState.status"));
        await core.ExecuteScriptAsync("window.openDiscordLogs();message.value='desktop chat';message.oninput();composer.requestSubmit()");
        await WaitForPage("(discordState.messages.some(m=>m.own&&m.channelId==='200000000000000007'&&m.text==='Local fixture response')&&discordState.messages.some(m=>m.own&&m.channelId==='200000000000000002'&&m.text.includes('[STOPPED]')))||discordState.status!=='Connected'",token);
        await core.ExecuteScriptAsync("""
            (()=>{
                const pick=document.querySelector('#discordChannel')
                pick.value='200000000000000007'
                pick.dispatchEvent(new Event('change'))

            })()
            """);
        await WaitForPage("discordDestination()==='200000000000000007' && !destinations.get('Discord').sending",token);
        await core.ExecuteScriptAsync("window.openDiscordLogs();message.value='second channel';message.oninput();composer.requestSubmit()");
        await WaitForPage("discordState.messages.some(m=>m.text==='[BOT] second channel')||discordState.status!=='Connected'",token);
        if(await core.ExecuteScriptAsync("""
            (()=>{
              const sent=discordState.messages.filter(m=>m.own)
              const primary=sent.filter(m=>m.channelId==='200000000000000002')
              const second=sent.filter(m=>m.channelId==='200000000000000007')
              return !eccErrors.length && primary.length===6 && second.filter(m=>!m.text.includes('[JOINABLE]')&&m.text!=='Saved fallback').length===2 &&
                primary.filter(m=>m.text.includes('[RECEIVED]')).length===2 &&
                primary.some(m=>m.text==='[BOT] desktop chat') &&
                primary.some(m=>m.text==='Hello Fixture'&&m.embed?.title==='Welcome Fixture'&&m.embed.fields[0].value===m.channelId) &&
                primary.some(m=>m.text.includes('[STARTING]')) && primary.some(m=>m.text.includes('[STOPPED]')) &&
                second.some(m=>m.text==='[BOT] second channel') && second.some(m=>m.text==='Local fixture response')
            })()
            """)!="true" || Directory.GetFiles(folder,"*.events").Length!=4)
            throw new InvalidOperationException("Discord fixture mismatch: "+await core.ExecuteScriptAsync("[eccErrors,discordState.status,discordState.messages.filter(m=>m.own).map(m=>[m.channelId,m.text.slice(0,26),m.embed?.title])]"));
        await WaitForPage("discordState.messages.some(m=>m.own&&m.channelId==='200000000000000007'&&m.text==='Saved fallback')",token);
        foreach(var kind in new[]{"Start","Stop"}){
            if(kind=="Stop")await VerifySmokeRoster(folder,token);
            await core.ExecuteScriptAsync("window.operationRequest('Save',{prefix:'FIX',kind:'"+kind+"',due:Date.now()+2000,repeat:'Once',profileRevision:profiles.find(p=>p.prefix==='FIX').setup.revision})");
            var tag=kind=="Start"?"[STARTING]":"[STOPPED]";
            await WaitForPage("discordState.messages.some(m=>m.own&&m.channelId==='200000000000000007'&&m.text.includes('"+tag+"'))",token);
        }
        if(await core.ExecuteScriptAsync("!eccErrors.length && discordState.messages.filter(m=>m.own&&m.channelId==='200000000000000002').length===6")!="true")
            throw new InvalidOperationException("Discord lifecycle notifications crossed channel boundaries.");
        await core.ExecuteScriptAsync("window.discordRequest('Disconnect')");
        await WaitForPage("!discordState.connected",token);
        async Task TestRouteChange(string oldKey,string newKey,bool commit){
            var reply=await servers!.ChangeIdentity(oldKey,newKey,"Rename",0,()=>Task.FromResult(commit?"{\"ok\":true}":"{\"ok\":false}"));
            if(reply.Contains("error"))throw new InvalidOperationException("Discord route test rejected.");
            var expected=commit?newKey:oldKey;
            await core.ExecuteScriptAsync("window.routeProof='';void discordRequest('Get').then(s=>window.routeProof=s.settings.prefixes[0]+'-'+s.settings.channels[1].prefixes[0])");
            await WaitForPage("!!window.routeProof",token);
            if(await core.ExecuteScriptAsync("routeProof==='"+expected+"-"+expected+"'")!="true")
                throw new InvalidOperationException("Discord permission or channel routing mismatch.");
        }
        await TestRouteChange("FIX","FIX2",false);
        await TestRouteChange("FIX","FIX2",true);
        await TestRouteChange("FIX2","FIX",true);
        Console.WriteLine("Discord profile routes passed migration and rollback.");
        Console.WriteLine("Discord passed: two channels, Live Logs routing, Patch embed, AI reply and fallback, ECC acknowledgements, results, scheduled notices and disconnect.");
    }

    private async Task VerifySmokeRoster(string folder,CancellationToken token)
    {
        var core=view.CoreWebView2;
        await WaitForPage("profiles.some(p=>p.prefix==='FIX'&&p.checked&&p.online&&p.gameIdentity&&p.joinable)",token);
        var pid=int.Parse(await core.ExecuteScriptAsync("Number(profiles.find(p=>p.prefix==='FIX').pid)"));
        var events=Path.Combine(folder,pid+".events");
        var log=Path.Combine(folder,"logs","latest.log");
        int Replies()=>File.ReadLines(log).Count(s=>s.Contains("There are 0 of a max of 20 players online:"));
        var before=Replies();
        await core.ExecuteScriptAsync("""
            window.smokeRoster=''
            void (async()=>{
              const p=profiles.find(p=>p.prefix==='FIX')
              for(let i=0;i<20;i++){
                const {result}=await serverRequest('players',p)
                if(!result.pending){
                  window.smokeRoster=result.players.length===0&&!result.note?'ok':'unconfirmed'
                  return
                }
                await new Promise(resolve=>setTimeout(resolve,250))
              }
              window.smokeRoster='timeout'
            })().catch(e=>window.smokeRoster=e.message)
            """);
        await WaitForPage("!!window.smokeRoster",token);
        if(await core.ExecuteScriptAsync("smokeRoster==='ok'")!="true" ||
           File.ReadLines(events).Count(x=>x=="list")!=1 || Replies()!=before+1)
            throw new InvalidOperationException("Scheduled stop requires a matched empty roster: "+await core.ExecuteScriptAsync("smokeRoster"));
    }
}
