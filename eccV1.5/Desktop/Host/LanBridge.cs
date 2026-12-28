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
    private readonly ConcurrentDictionary<string,(TaskCompletionSource<string> Result,Func<bool>? WorkspaceActive)> lanPending=new();
    private readonly LanTickets lanTickets=new();
    private LanAccounts? browserAccounts;
    private Func<Task>? restoreBrowserAccess;
    private string browserUpdateNotice="";
    // Browser settings use opaque tokens, and update admission has no caller number.
    // Keep those tokens out of the journal and use one positive number per operation.
    private static int browserTraceSequence;
    private static string BrowserTraceArea(string name)=>
        DesktopTrace.Context(name,1+(Interlocked.Increment(ref browserTraceSequence)&0x3fff_ffff),default);
    private Task<object> BrowserUpdateAsync(JsonElement input,Func<bool> active,CancellationToken cancel)=>
        InvokeAsync<object>(async ct=>{
            if(!active()||updates is not {} updater||!interfaceReady||updateClosing||shutdown.IsCancellationRequested)
                throw new LanAccountException("Wait for ECC to finish starting.");
            var op=input.GetProperty("op").GetString();
            if(op=="FinishInstallUpdate"){
                browserUpdateNotice=await InstallFromBrowserAsync(input.GetProperty("version").GetString()!,active,shutdown.Token)??"";
                if(browserUpdateNotice!="")DesktopTrace.Log("CONTEXT","ECC Updates","Browser update postponed. "+browserUpdateNotice);
                return new {message=browserUpdateNotice};
            }
            if(op=="InstallUpdate"){
                // This is admission only. The host must recheck after the browser
                // has received its acknowledgement, before making any changes.
                var started=Stopwatch.GetTimestamp();
                var area=BrowserTraceArea("Browser update admission");
                DesktopTrace.Log("DEBUG",area,"Checking the requested version, pending changes and server ownership.");
                try{
                    var status=updater.Status;
                    if(!status.staged||status.busy||!status.ready||status.version==""||status.version!=input.GetProperty("version").GetString())
                        throw new LanAccountException("Check the verified download and version again.");
                    if(updateReview||exitConfirmed||servers is not {} owner||owner.Exiting||pendingSettings||savingSettings||diagnosticsBusy||
                        profileChannel?.Idle!=true||agentRequests.Count!=0||!lanPending.IsEmpty)
                        throw new LanAccountException("Finish pending changes and operations before installing.");
                    if(owner.UpdateBlocker() is {} reason)throw new LanAccountException(reason);
                    browserUpdateNotice="";
                    DesktopTrace.Log("CONTEXT",area,"The verified version passed initial checks. No files installed. The host must recheck before shutdown.");
                    return new {message="Installation requested. ECC will recheck safety before disconnecting browsers."};
                }catch(LanAccountException ex){
                    DesktopTrace.Log("CONTEXT",area,"Installation stopped before acknowledgement. No server was stopped and ECC files are unchanged.");
                    DesktopTrace.Log("ERROR",area,ex.Message);
                    throw;
                }finally{
                    DesktopTrace.Log("PERF",area,"Version and update safety checks",Stopwatch.GetElapsedTime(started).TotalMilliseconds);
                }
            }
            if(op=="CheckRelease"){browserUpdateNotice="";_=updater.Check();}
            else if(op=="DownloadRelease")_=updater.Download();
            else if(op=="CancelUpdate")updater.Cancel();
            else if(op=="LaterRelease")updater.Later();
            else if(op=="SaveUpdatePreferences"){
                await updater.SaveAsync(input.GetProperty("channel").GetString(),input.GetProperty("automatic").GetBoolean(),input.GetProperty("download").GetBoolean());
                browserUpdateNotice="";
            }
            else if(op!="UpdateStatus")throw new InvalidOperationException();
            var view=(Dictionary<string,JsonElement>)UpdateView(updater);
            if(browserUpdateNotice!="")view["message"]=JsonSerializer.SerializeToElement(browserUpdateNotice);
            return view;
        },cancel);

    private async Task CloseListener()
    {
        var previous=lan;
        lan=null;
        lanTickets.Clear();
        foreach(var item in lanPending.Values)item.Result.TrySetCanceled();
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
            lanPending[id]=(result,action=="workspace"?()=>lan==sender&&valid():null);
            try{
                var message=JsonSerializer.Serialize(new {type="lan.dispatch",id,action,prefix,revision,expires,peer=grant.Username,device=grant.Device});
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
                var response=await result.Task.WaitAsync(TimeSpan.FromSeconds(action=="workspace"?105:6),token).ConfigureAwait(false);
                if(action is not ("status" or "workspace")){
                    using var doc=JsonDocument.Parse(response);
                    if(!doc.RootElement.GetProperty("ok").GetBoolean())lanTickets.Cancel(id);
                }
                return response;
            }catch{lanTickets.Cancel(id);throw;}
            finally{lanPending.TryRemove(id,out _);}
        }
        LanEndpoint? automatic=null, listening=null;
        async Task Start(LanEndpoint settings,bool persist=true){
            if(lan!=null)throw new InvalidOperationException();
            LanConsole? candidate=null;
            candidate=new LanConsole(root,accounts,settings,(a,p,r,g,check)=>Dispatch(candidate!,a,p,r,g,check));
            candidate.ProgramNotices=DesktopTrace.BrowserNotices;
            candidate.UpdateWorker=BrowserUpdateAsync;
            candidate.AccessWorker=(input,active,cancel)=>
                InvokeAsync<object>(async ct=>{
                    var op=input.GetProperty("op").GetString();
                    await lanGate.WaitAsync(ct);
                    try{
                        if(lan!=candidate||token.IsCancellationRequested||updateClosing)throw new InvalidOperationException();
                        void CheckOwner(){
                            ct.ThrowIfCancellationRequested();
                            if(updateReview||updateClosing||token.IsCancellationRequested||
                                !interfaceReady||!Local(core.Source)||!active())throw new InvalidOperationException();
                        }
                        CheckOwner();
                        // LanConsole serializes changes through acknowledgement. Do not
                        // leave a second lock or persist a stop when that response fails.
                        if(op is not ("AccessStatus" or "SaveAccess" or "StopAccess" or "FinishStopAccess"))throw new InvalidOperationException();
                        var endpoint=await Task.Run(()=>LanEndpoint.Load(root),ct);
                        var addresses=op=="FinishStopAccess"?Array.Empty<string>():await Task.Run(LanConsole.Addresses,ct);
                        var message="";
                        if(op=="SaveAccess"){
                            var selected=new LanEndpoint(input.GetProperty("ip").GetString()!,input.GetProperty("port").GetInt32(),
                                input.GetProperty("aliases").Deserialize<string[]>()!,input.GetProperty("autoStart").GetBoolean()).Validate();
                            var adapters=await Task.Run(()=>LanConsole.AdapterIds(selected.Ip),ct);
                            if(adapters.Length!=1||string.IsNullOrEmpty(adapters[0]))throw new LanAccountException("Choose an available private address.");
                            endpoint=selected with {Adapter=adapters[0]};
                            var bound=candidate.Url==endpoint.Urls[0]&&candidate.Adapter==endpoint.Adapter;
                            var check=await Task.Run(()=>endpoint.CheckAsync(ct,bound),ct);
                            if(!check.StartsWith(bound?"ECC is using this port.":"The port was available.",StringComparison.Ordinal))
                                throw new LanAccountException(check);
                            message="Saved for the next listener start. The current browser address is unchanged.";
                        }else if(op is "StopAccess" or "FinishStopAccess"){
                            endpoint=endpoint with {AutoStart=false};
                            message="Browser access will close after acknowledgement.";
                        }
                        CheckOwner();
                        if(op is "SaveAccess" or "FinishStopAccess"){
                            await Task.Run(()=>{
                                ct.ThrowIfCancellationRequested();
                                if(token.IsCancellationRequested||!active())throw new InvalidOperationException();
                                endpoint.Save(root);
                            },ct);
                            automatic=endpoint.AutoStart?endpoint:null;
                            if(op=="FinishStopAccess"){
                                CheckOwner();
                                await CloseListener();
                                message="Automatic start disabled. Browser access is closed.";
                            }
                            DesktopTrace.Log("CONTEXT","Browser access",message);
                        }
                        return new {addresses,ip=endpoint.Ip,port=endpoint.Port,aliases=endpoint.Aliases,autoStart=endpoint.AutoStart,
                            url=candidate.Url,urls=settings.Urls,fingerprint=candidate.Fingerprint,running=op is not ("StopAccess" or "FinishStopAccess"),message};
                    }finally{lanGate.Release();}
                },cancel);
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
                    if(persist)(settings with {Adapter=candidate.Adapter}).Save(root);
                },token);
                listening=settings;
                lan=candidate;
            }catch{await candidate.DisposeAsync();throw;}
        }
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
            var area=BrowserTraceArea("Browser access");
            try{
                using var doc=raw.Length>65536?await Task.Run(()=>JsonDocument.Parse(raw),token):JsonDocument.Parse(raw);
                var msg=doc.RootElement;
                if(!msg.TryGetProperty("type",out var type)||type.GetString() is not ("lan.result" or "lan.settings"))return;
                id=msg.GetProperty("id").GetString()!;
                if(type.GetString()=="lan.result"){
                    if(lanPending.TryGetValue(id,out var waiter))waiter.Result.TrySetResult(msg.GetProperty("result").GetRawText());
                    return;
                }
                var op=msg.GetProperty("op").GetString();
                if(op=="CheckWorkspace"){
                    DesktopTrace.Log("DEBUG",area,"Rechecking the browser session and tool permissions before dispatch.");
                    var key=msg.GetProperty("workspace").GetString()!;
                    var allowed=interfaceReady&&Local(core.Source)&&lanPending.TryGetValue(key,out var pending)&&
                        !pending.Result.Task.IsCompleted&&pending.WorkspaceActive?.Invoke()==true;
                    if(!allowed){
                        DesktopTrace.Log("CONTEXT",area,"ECC blocked the next browser tool request. Refresh the browser before trying again.");
                        DesktopTrace.Log("ERROR",area,"The pending workspace request, session or permission is no longer active.");
                    }
                    if(Local(core.Source))core.PostWebMessageAsJson(JsonSerializer.Serialize(new{type="lan.settings",id,result=new{allowed}}));
                    return;
                }
                DesktopTrace.Log("DEBUG",area,"Checking local browser access settings.");
                await lanGate.WaitAsync(token);
                try{
                    if(updateClosing)return;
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
                        // Saved changes are for the next listener. Never pair them with today's certificate.
                        var shown=LanEndpoint.ForDisplay(endpoint,current==null?null:listening);
                        var addresses=LanConsole.Addresses().OrderByDescending(a=>a==shown.Ip).ToArray();
                        view["addresses"]=JsonSerializer.SerializeToNode(addresses);
                        view["running"]=current!=null;
                        view["url"]=current?.Url??"";
                        view["fingerprint"]=current?.Fingerprint??"";
                        view["port"]=shown.Port;
                        view["aliases"]=JsonSerializer.SerializeToNode(shown.Aliases);
                        view["urls"]=JsonSerializer.SerializeToNode(shown.Urls);
                        if(!shown.Urls.SequenceEqual(endpoint.Urls,StringComparer.OrdinalIgnoreCase))
                            view["pendingUrls"]=JsonSerializer.SerializeToNode(endpoint.Urls);
                        view["autoStart"]=endpoint.AutoStart;
                        return JsonSerializer.Serialize(new {type="lan.settings",id,result=view});
                    },token);
                    if(!token.IsCancellationRequested&&Local(core.Source))core.PostWebMessageAsJson(response);
                    DesktopTrace.Log("CONTEXT",area,lan==null?"LAN browser access is off.":"LAN browser access is active.");
                }finally{lanGate.Release();}
            }catch(Exception ex){
                DesktopTrace.Log("CONTEXT",area,"The local browser settings request did not finish. Refresh Browser access to confirm the listener and saved settings before retrying.");
                DesktopTrace.Log("ERROR",area,"Local request failed ("+ex.GetType().Name+"). Review accounts, adapter and HTTPS port.");
                var error=ex is LanAccountException?ex.Message:"Check the local account store, private adapter, DNS names and HTTPS port. Refresh Browser access.";
                if(!token.IsCancellationRequested&&!view.IsDisposed&&Local(core.Source))
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {type="lan.settings",id,error}));
            }finally{DesktopTrace.Log("PERF",area,"Handled local bridge message",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
        };
    }
}
