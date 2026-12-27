using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private volatile LanConsole? lan;
    private readonly SemaphoreSlim lanGate=new(1);
    private readonly ConcurrentDictionary<string,TaskCompletionSource<string>> lanPending=new();
    private readonly LanTickets lanTickets=new();
    private LanAccounts? browserAccounts;
    private Func<Task>? restoreBrowserAccess;

    private async Task CloseListener()
    {
        var previous=lan;
        lan=null;
        lanTickets.Clear();
        foreach(var item in lanPending.Values)item.TrySetCanceled();
        if(previous!=null){
            try{await previous.DisposeAsync();}
            finally{if(browserAccounts!=null)await Task.Run(browserAccounts.Stop);}
        }
    }
    private async Task StopLanAsync()
    {
        await lanGate.WaitAsync();
        try{await CloseListener();}
        finally{lanGate.Release();}
    }

    private void AttachLan(CoreWebView2 core,Uri home,CancellationToken token)
    {
        var accounts=browserAccounts=new LanAccounts(root);
        var path=home.GetLeftPart(UriPartial.Path);
        bool Local(string url)=>Uri.TryCreate(url,UriKind.Absolute,out var uri)&&uri.GetLeftPart(UriPartial.Path)==path;
        async Task<string> Dispatch(LanConsole sender,string action,string prefix,string revision,LanGrant grant,Func<bool> valid)
        {
            var id=Guid.NewGuid().ToString("N");
            var result=new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
            var expires=DateTimeOffset.UtcNow.AddSeconds(5).ToUnixTimeMilliseconds();
            lanPending[id]=result;
            try{
                var message=JsonSerializer.Serialize(new {type="lan.dispatch",id,action,prefix,revision,expires,peer=grant.Username});
                BeginInvoke(new Action(()=>{
                    try{
                        if(lan!=sender||token.IsCancellationRequested||!interfaceReady||!Local(core.Source)||!lanPending.ContainsKey(id)){
                            result.TrySetCanceled();return;
                        }
                        if(action!="status"){
                            if(!valid()){result.TrySetCanceled();return;}
                            if(action is not ("exit-review" or "workspace"))lanTickets.Issue(id,action,prefix,grant,()=>lan==sender&&valid());
                        }
                        core.PostWebMessageAsJson(message);
                    }catch(Exception e){result.TrySetException(e);}
                }));
                var response=await result.Task.WaitAsync(TimeSpan.FromSeconds(action=="workspace"?90:6),token).ConfigureAwait(false);
                if(action is not ("status" or "workspace")){
                    using var doc=JsonDocument.Parse(response);
                    if(!doc.RootElement.GetProperty("ok").GetBoolean())lanTickets.Cancel(id);
                }
                return response;
            }catch{lanTickets.Cancel(id);throw;}
            finally{lanPending.TryRemove(id,out _);}
        }
        async Task Start(LanEndpoint settings){
            if(lan!=null)throw new InvalidOperationException();
            LanConsole? candidate=null;
            candidate=new LanConsole(root,accounts,settings,(a,p,r,g,check)=>Dispatch(candidate!,a,p,r,g,check));
            if(profileChannel is {} profiles)candidate.ConfigWorker=profiles.BrowserConfig;
            candidate.PhoneWorker=(prefix,op,args,grant,active,cancel)=>
                InvokeAsync<object>(async ct=>{
                    bool Current()=>lan==candidate&&!token.IsCancellationRequested&&interfaceReady&&Local(core.Source)&&active();
                    if(servers==null||!Current())throw new InvalidOperationException();
                    return await servers.LanPhone(prefix,op,args,grant,Current,ct);
                },cancel);
            try{
                await Task.Run(async ()=>{
                    await candidate.StartAsync(token);
                    (settings with {Adapter=candidate.Adapter}).Save(root);
                },token);
                lan=candidate;
            }catch{await candidate.DisposeAsync();throw;}
        }
        LanEndpoint? automatic=null;
        restoreBrowserAccess=async ()=>{
            bool initial=true,reported=false;
            try{
                while(!token.IsCancellationRequested){
                    await lanGate.WaitAsync(token);
                    try{
                        if(initial){
                            initial=false;
                            var saved=await Task.Run(()=>LanEndpoint.Load(root),token);
                            if(saved.AutoStart&&saved.Adapter.Length>0)automatic=saved;
                        }
                        if(lan is {} running&&!await Task.Run(running.Available,token)){
                            await CloseListener();
                            DesktopTrace.Log("WARN","Browser access","Selected adapter changed. Closed the listener and ended temporary sessions.");
                        }
                        if(lan==null&&automatic is {} address&&!updateClosing){
                            if(await Task.Run(address.IsAvailable,token)){
                                await Start(address);
                                reported=false;
                            }else if(!reported){
                                DesktopTrace.Log("WARN","Browser access","Waiting for the saved address on its original adapter.");
                                reported=true;
                            }
                        }
                    }catch(Exception ex) when(!token.IsCancellationRequested){
                        if(!reported)DesktopTrace.Log("ERROR","Browser access","Automatic start unavailable ("+ex.GetType().Name+"). Check the saved adapter in Browser access.");
                        reported=true;
                    }finally{lanGate.Release();}
                    await Task.Delay(TimeSpan.FromSeconds(reported?15:5),token);
                }
            }catch(OperationCanceledException) when(token.IsCancellationRequested){}
        };
        core.WebMessageReceived+=async (_,e)=>{
            if(updateClosing||token.IsCancellationRequested||!Local(e.Source))return;
            var raw=e.WebMessageAsJson;
            if(!raw.Contains("\"lan.settings\"",StringComparison.Ordinal)&&!raw.Contains("\"lan.result\"",StringComparison.Ordinal))return;
            var start=Stopwatch.GetTimestamp();
            var id="";
            try{
                using var doc=raw.Length>65536?await Task.Run(()=>JsonDocument.Parse(raw),token):JsonDocument.Parse(raw);
                var msg=doc.RootElement;
                if(!msg.TryGetProperty("type",out var type)||type.GetString() is not ("lan.result" or "lan.settings"))return;
                id=msg.GetProperty("id").GetString()!;
                if(type.GetString()=="lan.result"){
                    if(lanPending.TryGetValue(id,out var waiter))waiter.TrySetResult(msg.GetProperty("result").GetRawText());
                    return;
                }
                var op=msg.GetProperty("op").GetString();
                DesktopTrace.Log("DEBUG","Browser access","Checking local browser access settings.");
                await lanGate.WaitAsync(token);
                try{
                    if(op=="Stop"){automatic=null;await CloseListener();}
                    if(op is "Start" or "CheckAddress"){
                        var aliases=msg.GetProperty("aliases").Deserialize<string[]>()??[];
                        var selected=new LanEndpoint(msg.GetProperty("ip").GetString()!,msg.GetProperty("port").GetInt32(),aliases,
                            op=="Start"&&msg.GetProperty("autoStart").GetBoolean());
                        if(op=="CheckAddress"){
                            bool bound=lan?.Url==selected.Urls.FirstOrDefault();
                            var message=await Task.Run(()=>selected.CheckAsync(token,bound),token);
                            if(!token.IsCancellationRequested&&Local(core.Source))
                                core.PostWebMessageAsJson(JsonSerializer.Serialize(new{type="lan.settings",id,result=new{message}}));
                            return;
                        }
                        await Start(selected);
                        automatic=selected.AutoStart?selected with {Adapter=lan!.Adapter}:null;
                    }
                    var current=lan;
                    var response=await Task.Run(()=>{
                        var endpoint=LanEndpoint.Load(root);
                        if(op=="Stop"){endpoint=endpoint with {AutoStart=false};endpoint.Save(root);}
                        var view=JsonSerializer.SerializeToNode(accounts.Manage(op is "Start" or "Stop"?JsonSerializer.SerializeToElement(new{op="List"}):msg))!.AsObject();
                        var addresses=LanConsole.Addresses().OrderByDescending(a=>a==endpoint.Ip).ToArray();
                        view["addresses"]=JsonSerializer.SerializeToNode(addresses);
                        view["running"]=current!=null;
                        view["url"]=current?.Url??"";
                        view["fingerprint"]=current?.Fingerprint??"";
                        view["port"]=endpoint.Port;
                        view["aliases"]=JsonSerializer.SerializeToNode(endpoint.Aliases);
                        view["urls"]=JsonSerializer.SerializeToNode(endpoint.Urls);
                        view["autoStart"]=endpoint.AutoStart;
                        return JsonSerializer.Serialize(new {type="lan.settings",id,result=view});
                    },token);
                    if(!token.IsCancellationRequested&&Local(core.Source))core.PostWebMessageAsJson(response);
                    DesktopTrace.Log("CONTEXT","Browser access",lan==null?"LAN browser access is off.":"LAN browser access is active.");
                }finally{lanGate.Release();}
            }catch(Exception ex){
                DesktopTrace.Log("ERROR","Browser access","Local request failed ("+ex.GetType().Name+"). Review accounts, adapter and HTTPS port.");
                var error=ex is LanAccountException?ex.Message:"Check the local account store, private adapter, DNS names and HTTPS port. Refresh Browser access.";
                if(!token.IsCancellationRequested&&!view.IsDisposed&&Local(core.Source))
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {type="lan.settings",id,error}));
            }finally{DesktopTrace.Log("PERF","Browser access","Handled local bridge message",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
        };
    }
}
