using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Text.Json;
namespace Ecc.Desktop;
internal sealed partial class DesktopWindow
{
    internal static async Task ProbeProviderFormats(){
        if(AgentIds.Length!=6)throw new Exception("Expected all six provider configurations");
        foreach(var provider in AgentIds){
            foreach(bool test in new[]{true,false}){
                using var handler=new AgentFixture();
                var text=await AgentProviders.RunAsync(provider,"http://127.0.0.1","fixture","offline-agent-secret",
                    "offline-agent-message",test,CancellationToken.None,handler);
                if(test?!text.StartsWith("Connected."):text!="offline response")throw new Exception("Adapter response "+provider);
            }
        }
        Console.WriteLine("PASS six adapter probes and six chats with offline HTTP fixtures");
    }
}
internal sealed partial class ServerChannel
{
    [STAThread]
    public static int Main(string[] args){
        using var host=new Form{ShowInTaskbar=false,Opacity=0,ClientSize=new Size(1366,768)};
        using var view=new WebView2{Dock=DockStyle.Fill};
        host.Controls.Add(view);
        var result=1;
        host.Shown+=async (_,_)=>{
            try{
                await Probe(view,args[0],args[1]).WaitAsync(TimeSpan.FromSeconds(60));
                result=0;
            }catch(Exception e){Console.Error.WriteLine(e);}
            finally{host.Close();}
        };
        Application.Run(host);
        return result;
    }

    // The fixture replaces the worker and provider dispatcher only. It exercises
    // the production tools pane, grant/revoke policy and local projection.
    private static async Task Probe(WebView2 view,string fixture,string runtime){
        using var trace=new DesktopTrace(fixture,true);
        await DesktopWindow.ProbeProviderFormats();
        using var server=new ServerChannel(fixture,fixture,CancellationToken.None);
        server.running.UnionWith(["MC","PZ"]);
        Directory.CreateDirectory(Path.Combine(fixture,"Config"));
        File.WriteAllText(Path.Combine(fixture,"Config","DesktopOperations.json"),"""
            {"schema":1,"schedules":[{"prefix":"MC","kind":"Start","enabled":true}],"history":[
              {"prefix":"PZ","kind":"Stop","status":"Failed","time":1700000000001},
              {"prefix":"MC","kind":"Restart","status":"Interrupted","time":1700000000000,"message":"PRIVATE"}]}
            """);
        var home=new Uri(Path.Combine(fixture,"probe.html"));
        File.WriteAllText(home.LocalPath,"""
            <!doctype html><meta charset=utf-8>
            <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'">
            <link rel=stylesheet href="desktop.css"><link rel=stylesheet href="agents.css"><link rel=stylesheet href="agent-tools.css">
            <script src="agent-tools.js"></script>
            <section class="ecc-agents" style="width:100%;height:100vh">
              <div class="ea-title"><small></small><span class="ea-help"></span></div>
              <div class="ea-pane"><div class="ea-bar"></div><div class="ea-note"></div><div class="ea-content"></div></div>
            </section>
            <script>
            const profiles=[{prefix:'PZ',profile:'Other',online:true},{prefix:'MC',profile:'Fixture',online:true}]
            const q=s=>document.querySelector(s),pending=new Map(),times=[]
            let seq=0
            window.agentRequest=(op,args)=>new Promise(resolve=>{
              pending.set(++seq,resolve)
              chrome.webview.postMessage({id:seq,op,...args})
            })
            chrome.webview.addEventListener('message',e=>{
              const {id,result}=e.data
              pending.get(id)(result)
              pending.delete(id)
            })
            function check(ok,msg){if(!ok)throw Error(msg)}
            const frame=()=>new Promise(requestAnimationFrame)
            async function click(id){
              const b=q('#at-'+id),start=performance.now()
              check(b&&!b.disabled&&b.offsetWidth&&b.offsetHeight,'Unavailable '+id)
              b.click()
              do{await frame()}while(pending.size)
              await frame()
              return +(performance.now()-start).toFixed(1)
            }
            async function test(){
              eccAgentTools.mount(q('section'),{provider:'hermes',name:'Hermes'})
              check(q('#at-allow').disabled,'Observer action limit')
              q('#at-prefix').value='MC'
              const grantMs=await click('grant')
              check(q('.ea-title small').textContent==='Observer · MC'&&!q('#at-review'),'Observer grant')
              for(let i=0;i<6;i++)times.push(await click('inspect'))
              const text=q('.at-review').innerText
              for(const s of ['joinable','Players 3','12.34','Minecraft','Active','missing','1 enabled','Interrupted'])
                check(text.includes(s),'Missing scoped field '+s)
              check(!/PRIVATE|Players 98|PZ|Stop/.test(text),'Unscoped display')
              const disableMs=await click('disable')
              check(!q('#at-inspect')&&document.body.innerText.includes('Agent tools disabled'),'Disable')
              times.sort((a,b)=>a-b)
              return {grantMs,inspectMs:times,disableMs}
            }
            test().then(result=>window.done={result}).catch(e=>window.done={error:e.message})
            </script>
            """);
        var options=DesktopWindow.DesktopBrowserOptions();
        options.AdditionalBrowserArguments+=" --disable-background-networking --host-resolver-rules=\"MAP * ~NOTFOUND\"";
        var env=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(fixture,"Browser"),options);
        await view.EnsureCoreWebView2Async(env);
        var core=view.CoreWebView2;
        core.NavigationStarting+=(_,e)=>e.Cancel=e.Uri!=home.AbsoluteUri;
        int reads=0;
        var failure=new TaskCompletionSource<Exception>();
        AgentDelegation.Scope? granted=null;
        core.WebMessageReceived+=(_,e)=>{
            try{
                if(e.Source!=home.AbsoluteUri)throw new Exception("Unexpected origin");
                using var doc=JsonDocument.Parse(e.WebMessageAsJson);
                var p=doc.RootElement;
                string Get(string k)=>p.GetProperty(k).GetString()!;
                if(Get("prefix")!="MC"||Get("provider")!="hermes")throw new Exception("Scope changed");
                object result;
                switch(Get("op")){
                    case "GrantTools":
                        result=server.GrantTools(Get("provider"),Get("prefix"),Get("role"),p.GetProperty("allowStop").GetBoolean());
                        granted=server.delegated;
                        break;
                    case "Inspect":
                        if(granted==null||!server.delegation.Read(granted).Allowed||
                            server.delegation.Read(granted with {Profile="PZ"}).Allowed)throw new Exception("Grant enforcement");
                        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
                        var packet=JsonSerializer.SerializeToElement(new {ok=true,servers=new object[]{
                            new {prefix="MC",knownGame="Minecraft",online=true,joinable=true,started=now-60000,
                                players=3,playersObserved=now-500,playersUntil=now+3000,tree=new {time=now,cpu=12.34,ram=3}},
                            new {prefix="PZ",players=98}},logs=new[]{new {prefix="MC",level="WARN",logEvent="missing",text="PRIVATE"}}});
                        result=new {status="observed",snapshot=AgentObservation.Project(packet,"MC",fixture,new {enabled=true,state="Active",destination="PRIVATE"})};
                        reads++;
                        break;
                    case "DisableTools":
                        result=new {status=server.DisableTools().Status};
                        break;
                    default:throw new Exception("Unexpected operation");
                }
                var reply=JsonSerializer.Serialize(new {id=p.GetProperty("id").GetInt32(),result});
                if(reply.Contains("PRIVATE"))throw new Exception("Private data in bridge");
                core.PostWebMessageAsJson(reply);
            }catch(Exception ex){failure.TrySetResult(ex);}
        };
        core.Navigate(home.AbsoluteUri);
        for(int i=0;i<400;i++){
            await Task.Delay(35);
            if(failure.Task.IsCompleted)throw await failure.Task;
            var done=await core.ExecuteScriptAsync("window.done");
            if(done=="null")continue;
            using var receipt=JsonDocument.Parse(done);
            if(!receipt.RootElement.TryGetProperty("result",out _)||reads!=6||granted==null||
                server.delegated!=null||server.delegation.Read(granted).Allowed)throw new Exception("Native probe failed "+done);
            Console.WriteLine("PASS WebView2 observer grant, six scoped inspections, cross-profile denial and revocation. Click through second animation frame (ms) "+done);
            return;
        }
        throw new TimeoutException("Native agent tools fixture did not finish.");
    }
}
