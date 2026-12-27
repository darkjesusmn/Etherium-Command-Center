using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    // Exercise the production game dispatcher without attaching schedulers or other channels.
    internal Task FixtureMessage(CoreWebView2 core,JsonElement packet,IEnumerable<object>? files)
        =>HandleTool(core,packet,page,files);
    internal bool HasJar(string path)=>jarImports.TryGetValue("TEST",out var selected)&&
        selected.Path==path&&selected.Token.Length==64;
}

internal static class NativeModTest
{
    [STAThread]
    static int Main(string[] args)
    {
        var root=args[0];
        using var trace=new DesktopTrace(Path.Combine(root,args[2]),true);
        using var form=new Form {ShowInTaskbar=false,StartPosition=FormStartPosition.Manual,
            Location=new(-3000,-3000),ClientSize=new(1280,800),Opacity=0.01};
        using var view=new WebView2 {Dock=DockStyle.Fill};
        form.Controls.Add(view);
        var result=1;
        form.Shown+=async (_,_)=>{
            try{
                var receipt=await Exercise(view,root,args[1],args[2]).WaitAsync(TimeSpan.FromSeconds(100));
                File.WriteAllText(Path.Combine(root,args[2],"NativeJar.txt"),receipt);
                Console.WriteLine(receipt);
                result=0;
            }catch(Exception ex){Console.Error.WriteLine(ex);}
            finally{form.Close();}
        };
        Application.Run(form);
        return result;
    }

    static async Task<string> Exercise(WebView2 view,string root,string runtime,string game)
    {
        using var shutdown=new CancellationTokenSource();
        var data=Path.Combine(root,game);
        var jar=Directory.GetFiles(Path.Combine(data,"Picked"),"*.jar").Single();
        using var channel=new ServerChannel(root,data,shutdown.Token);
        var options=new CoreWebView2EnvironmentOptions("--disable-background-networking --disable-component-update --disable-sync --host-resolver-rules=\"MAP * ~NOTFOUND\" --no-proxy-server --disable-gpu");
        var environment=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(data,"WebView"),options);
        await view.EnsureCoreWebView2Async(environment);
        var core=view.CoreWebView2;
        var home=new Uri(Path.Combine(root,"Desktop","Web",game+".html")).AbsoluteUri;
        Exception? failure=null;
        var ops=new List<string>();
        var attached=0;
        string? applied=null;
        core.NavigationStarting+=(_,e)=>e.Cancel=e.Uri!=home;
        core.AddWebResourceRequestedFilter("*",CoreWebView2WebResourceContext.All);
        core.WebResourceRequested+=(_,e)=>{
            if(new Uri(e.Request.Uri).IsFile)return;
            e.Response=environment.CreateWebResourceResponse(null,403,"Offline","");
            failure=new InvalidOperationException("Unexpected external resource request.");
        };
        core.WebMessageReceived+=async (sender,e)=>{
            try{
                if(e.Source!=home)throw new InvalidOperationException("Unexpected message source.");
                using var doc=JsonDocument.Parse(e.WebMessageAsJson);
                var body=doc.RootElement;
                var payload=body.GetProperty("profile");
                var action=payload.GetProperty("operation").GetString();
                var op=action=="Inspect"?"Inspect":payload.GetProperty("op").GetString()!;
                if(body.GetProperty("type").GetString()!="tools.game"||action is not ("Inspect" or "Mod")||
                   op is not ("Inspect" or "Versions" or "Search" or "Plan" or "Apply" or "History" or "Restore")||
                   payload.GetProperty("prefix").GetString()!="TEST"||payload.TryGetProperty("localJar",out _)||
                   e.WebMessageAsJson.Contains(Path.GetFileName(jar),StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Unexpected request or path in browser payload.");
                var files=e.AdditionalObjects?.ToArray()??[];
                ops.Add(op);
                if(op=="Plan"){
                    if(!payload.GetProperty("manual").GetBoolean()||files.Length!=1||
                       files[0] is not CoreWebView2File selected||selected.Path!=jar)
                        throw new InvalidOperationException("Expected exactly one native publisher file.");
                    attached++;
                }else if(files.Length!=0)throw new InvalidOperationException("File attachment outside Plan.");
                if(op=="Apply"&&applied==null){
                    if(!payload.GetProperty("manual").GetBoolean()||!channel.HasJar(jar))
                        throw new InvalidOperationException("Review did not bind the native file.");
                    applied=payload.GetRawText();
                }
                await channel.FixtureMessage(core,body,files);
            }catch(Exception ex){failure=ex;}
        };
        Task<string> Js(string expression)=>core.ExecuteScriptAsync(expression);
        async Task Wait(string expression){
            for(int i=0;i<180;i++){
                if(failure!=null)throw failure;
                if(await Js("Boolean("+expression+")")=="true")return;
                var error=await Js("window.failure||''");
                if(error is not ("\"\"" or "null"))throw new InvalidOperationException(error);
                await Task.Delay(80);
            }
            throw new TimeoutException(expression+" / "+string.Join(",",ops)+" / "+await Js("document.body.innerText.slice(-1200)"));
        }
        async Task Click(string name){
            await Wait($"btn('{name}')");
            await Js($"btn('{name}').click()");
        }
        core.Navigate(home);
        await Wait("typeof btn==='function' && !window.eccChangesPending() && btn('Discover')");
        await Click("Discover");
        await Click("Releases");
        await Wait("document.querySelector('[aria-label=\"Publisher-authorized JAR\"]')");
        await Js("setField('Exact game version','1.21.1');if(p.id==='mc')setField('Mod loader','Fabric')");
        await Wait("btn('Choose local JAR')");

        // Intercept the browser's actual single-file chooser. No OS dialog, global input,
        // debugging port, fabricated File object or JS path is needed.
        var chosen=new TaskCompletionSource<int>(TaskCreationOptions.RunContinuationsAsynchronously);
        var receiver=core.GetDevToolsProtocolEventReceiver("Page.fileChooserOpened");
        receiver.DevToolsProtocolEventReceived+=(_,e)=>{
            try{
                using var doc=JsonDocument.Parse(e.ParameterObjectAsJson);
                if(doc.RootElement.GetProperty("mode").GetString()!="selectSingle")
                    throw new InvalidOperationException("Multiple files permitted.");
                chosen.TrySetResult(doc.RootElement.GetProperty("backendNodeId").GetInt32());
            }catch(Exception ex){chosen.TrySetException(ex);}
        };
        await core.CallDevToolsProtocolMethodAsync("Page.enable","{}");
        await core.CallDevToolsProtocolMethodAsync("DOM.enable","{}");
        await core.CallDevToolsProtocolMethodAsync("Page.setInterceptFileChooserDialog","{\"enabled\":true}");
        await core.CallDevToolsProtocolMethodAsync("Runtime.evaluate",
            JsonSerializer.Serialize(new {expression="btn('Choose local JAR').click()",userGesture=true}));
        var backendNodeId=await chosen.Task.WaitAsync(TimeSpan.FromSeconds(6));
        await core.CallDevToolsProtocolMethodAsync("DOM.setFileInputFiles",
            JsonSerializer.Serialize(new {backendNodeId,files=new[]{jar}}));
        await Click("Confirm changes");
        await Wait("btn('Restore backup')");
        var target=Path.Combine(data,"Games","TEST","mods","example.jar");
        if(attached!=1||applied==null||channel.HasJar(jar)||!File.ReadAllBytes(jar).SequenceEqual(File.ReadAllBytes(target)))
            throw new InvalidOperationException("Install bytes or token consumption failed.");
        await Js("window.toolRequest('game',p,{..."+applied+",job:crypto.randomUUID()}).then(()=>window.failure='Replay succeeded',e=>window.replay=e.message)");
        await Wait("window.replay?.includes('Choose the publisher JAR again')");
        await Click("Restore backup");
        await Click("Restore");
        await Wait("!window.eccChangesPending() && panel.innerText.includes('Restored')");
        if(File.Exists(target)||!File.Exists(jar)||!ops.Contains("Restore")||failure!=null)
            throw new InvalidOperationException("Restore verification failed.",failure);
        shutdown.Cancel();
        return $"PASS {DateTimeOffset.UtcNow:O} / portable WebView2 {core.Environment.BrowserVersionString}\n"+
            $"Single chooser via CDP, one native CoreWebView2File on Plan, token-only Apply, byte match, replay rejected, restore verified.\n"+
            $"Offline provider fixture, synthetic {game} profile. Calls: {string.Join(", ",ops)}";
    }
}
