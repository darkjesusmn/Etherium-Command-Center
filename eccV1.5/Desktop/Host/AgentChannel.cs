using Microsoft.Web.WebView2.Core;
using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    private sealed record AdminReview(AgentDelegation.Scope Owner,MaintenanceTarget Target,string Id,string Kind,long At,string Destination);
    private AdminReview? taskReview;
    private readonly Queue<long> taskAttempts=new();

    private static string? FileActionGame(string kind)=>kind switch {
        "EnableMod" or "DisableMod"=>"ProjectZomboid",
        "EnableHytaleMod" or "DisableHytaleMod"=>"Hytale",
        "EnableSptMod" or "DisableSptMod"=>"SPT",
        "EnablePvp" or "DisablePvp" or "EnableForceGamemode" or "DisableForceGamemode" or
        "EnableFlight" or "DisableFlight" or "EnableNether" or "DisableNether"=>"Minecraft",
        _=>null
    };

    // Exchange only a fixed action code and a scoped observation with the provider.
    // The trusted desktop applies the one-use receipt through the normal editors.
    internal async Task<object> AdminTask(string agent,string prefix,string operation,string kind,string id,string destination,
        Func<string,CancellationToken,Task<string>> ask,string revision="")
    {
        if(delegated is not {Role:"Administrator"} scope||scope.Agent!=agent||scope.Profile!=prefix)
            throw new InvalidDataException("Grant Administrator access for this profile first.");
        string area=$"DesktopOwner/{scope.Agent}/Administrator [{prefix}]";
        var current=taskReview;
        bool offline=ReferenceEquals(scope,fileGrant);
        bool Expired(AdminReview review)=>updateClock.GetElapsedTime(review.At)>=TimeSpan.FromSeconds(60);
        async Task<MaintenanceTarget> Target(string action,string hash){
            if(!offline)return AgentTarget(await MaintenanceRequest(new{action="Status",prefix,profileRevision=hash,agentReview=true},
                shutdown,beforeDispatch:Dispatch),prefix);
            if(hash.Length!=64||!hash.All(char.IsAsciiHexDigitUpper)||InUse(prefix))throw new InvalidDataException("Review the offline profile.");
            var game=FileActionGame(action)??throw new InvalidDataException("Choose a supported offline action.");
            await MaintenanceRequest(new{action="Preflight",prefix,profileRevision=hash,requiredGame=game},shutdown,beforeDispatch:Dispatch);
            if(InUse(prefix))throw new InvalidDataException("The server is no longer offline.");
            return new(prefix,hash,0,0);
        }
        void Dispatch()=>Check(true);
        void Check(bool dispatch=false){
            if(!ReferenceEquals(scope,delegated)||MaintenanceHeld||PausedForRecovery||LostWorker||Exiting||UpdateClosing||
                planningClosed||recoveryKeys.Length>0||analyzing||shutdown.IsCancellationRequested||
                (dispatch?pending!=1:Working||CheckMaintenanceAccess()!=MaintenanceReadiness.Ready))
                throw new InvalidDataException("Resolve current server operations first.");
            Require(delegation.Read(scope));
        }
        if(operation=="DismissTask"&&current!=null&&ReferenceEquals(current.Owner,scope)&&current.Id==id){
            taskReview=null;
            DesktopTrace.Log("CONTEXT",area,"Owner dismissed "+current.Kind);
            return new{status="cancelled"};
        }
        Check();
        if(operation=="ReviewTask"){
            if(offline ? FileActionGame(kind)==null||!Guid.TryParseExact(destination,"D",out var choice)||choice==Guid.Empty
                :kind is not ("EnableAutoRestart" or "DisableAutoRestart" or "ScheduleRestart" or "DiscordNotice")||
                (kind=="DiscordNotice"?!System.Text.RegularExpressions.Regex.IsMatch(destination,@"\A[0-9]{15,20}\z"):destination!=""))
                throw new InvalidDataException("Choose a supported operation and destination.");
            if(current!=null&&!Expired(current))throw new InvalidDataException("Approve or dismiss the current request before requesting another review.");
            while(taskAttempts.TryPeek(out var at)&&updateClock.GetElapsedTime(at)>=TimeSpan.FromMinutes(1))taskAttempts.Dequeue();
            if(taskAttempts.Count>=5)throw new InvalidDataException("Wait a minute before requesting another review.");
            taskAttempts.Enqueue(updateClock.GetTimestamp());
            taskReview=null;
            DesktopTrace.Log("DEBUG",area,"Review requested for "+kind);
            MaintenanceTarget? before=null;
            string response;
            if(offline){
                before=await Target(kind,revision);
                Check();
                using var call=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
                providerCall=call;
                call.CancelAfter(TimeSpan.FromSeconds(60));
                try{
                    response=await ask("Owner requests "+kind+" for an offline "+FileActionGame(kind)+" server. ECC will verify the saved revision and require human approval. Return only PROPOSE or HOLD.",call.Token);
                    call.Token.ThrowIfCancellationRequested();
                }finally{providerCall=null;}
            }else{
                // Bind approval to the exact worker snapshot summarized for the provider.
                var review=JsonSerializer.SerializeToElement(await AgentTool(agent,prefix,"Analyze","",(summary,ct)=>
                    ask(summary+" For this summary review "+kind+" for the owner. ScheduleRestart means one restart in 30 minutes. DiscordNotice announces a maintenance review. Instead of prose return only PROPOSE or HOLD.",ct),
                    reviewed:target=>before=target));
                response=review.GetProperty("text").GetString()??"";
            }
            Check();
            if(response.Trim()!="PROPOSE"){
                DesktopTrace.Log("CONTEXT",area,"Provider did not propose "+kind);
                return new{status="hold"};
            }
            if(before==null)throw new InvalidDataException("Review the current server again.");
            var pendingTask=new AdminReview(scope,before,Guid.NewGuid().ToString("N"),kind,updateClock.GetTimestamp(),destination);
            taskReview=pendingTask;
            DesktopTrace.Log("CONTEXT",area,"Owner review required for "+kind);
            return new{status="pending",id=pendingTask.Id,prefix,kind,destination,expiresInSeconds=60};
        }
        if(operation!="ApproveTask"||current==null||id!=current.Id||!ReferenceEquals(scope,current.Owner))
            throw new InvalidDataException("Review the current action again.");
        taskReview=null;
        if(Expired(current))throw new InvalidDataException("Approval expired. Review the current action again.");
        var latest=await Target(current.Kind,current.Target.Revision);
        Check();
        var utc=updateClock.GetUtcNow().ToUnixTimeMilliseconds();
        var remaining=(long)Math.Min(delegation.Remaining(scope).TotalMilliseconds,
            (TimeSpan.FromSeconds(60)-updateClock.GetElapsedTime(current.At)).TotalMilliseconds);
        if(latest!=current.Target||remaining<=0)
            throw new InvalidDataException("The target changed or approval expired.");
        DesktopTrace.Log("CONTEXT",area,"Owner authorized one "+current.Kind+". Awaiting desktop result.");
        return new{status="authorized",prefix,id,kind=current.Kind,destination=current.Destination,revision=latest.Revision,
            pid=latest.Pid,started=latest.Started,gameIdentity=latest.GameIdentity,expires=utc+remaining};
    }

    // A review can open an editor only after the owner chooses to follow up.
    // Never interpret returned text as editor data, command arguments or paths.
    internal async Task<object> ReviewAction(string agent,string prefix,string tool,Func<string,CancellationToken,Task<string>> ask)
    {
        if(delegated is not { } scope || scope.Role=="Observer" || scope.Agent!=agent || scope.Profile!=prefix ||
            tool is not ("Server Commands" or "Config Editor" or "Profile Editor" or "Server Manager" or
                "Minecraft Mods" or "SPT Mods" or "Hytale Mods" or "Mods & Workshop" or "Hytale Manager" or
                "Operations" or "Discord" or "Server Control" or "Log Explorer"))
            throw new InvalidDataException("Choose an authorized tool and profile.");
        var area=$"DesktopOwner/{scope.Agent}/{scope.Role} [{scope.Profile}]";
        DesktopTrace.Log("DEBUG","Agent review",area+" requested "+tool);
        var result=await AgentTool(agent,prefix,"Analyze","",(summary,ct)=>
            ask("The owner is considering opening "+tool+". Give a short risk assessment and next steps for that tool. No commands, URLs or executable content. "+summary,ct));
        DesktopTrace.Log("CONTEXT","Agent review",area+" received advice for "+tool+". No changes applied.");
        return result;
    }
}

internal sealed partial class DesktopWindow
{
    private sealed record AgentConfig(string provider,string endpoint="",string webUrl="",string model="",string key="");
    private static readonly string[] AgentIds=["hermes","local","grok","claude","codex","chatgpt"];

    private static string AgentAddress(string input,bool web)
    {
        if(input=="")return "";
        var address=input.Contains("://")?input:"http://"+input;
        if(input.Length<=2048 && !input.Any(char.IsWhiteSpace) && !input.Any(char.IsControl) &&
           input.IndexOfAny(['\\','?','#','@'])<0 &&
           Uri.TryCreate(address,UriKind.Absolute,out var url) && url.Scheme is "http" or "https" &&
           url.Port>0 && (web||url.AbsolutePath=="/") &&
           (url.Host=="localhost" || IPAddress.TryParse(url.DnsSafeHost,out var ip) &&
           (IPAddress.IsLoopback(ip)||ip.GetAddressBytes() is [10,_,_,_] or [192,168,_,_] or [172,>=16 and <=31,_,_])))
            return web?url.AbsoluteUri:url.GetLeftPart(UriPartial.Authority);
        throw new InvalidDataException("Use localhost or a private IPv4 address and port. Only web addresses can include a path.");
    }

    // Called only on the independent metrics task. Reuse the saved Local LLM
    // endpoint and the same LAN/credential rules as interactive requests.
    internal static (string endpoint,string key) ReadMetricsEndpoint(string path){
        if(!File.Exists(path))return ("","");
        var local=AgentStorage(path).Single(a=>a.provider=="local");
        var endpoint=AgentAddress(local.endpoint,false);
        if(endpoint=="")return ("","");
        if(local.key!=""&&new Uri(endpoint) is {IsLoopback:false,Scheme:"http"})
            throw new InvalidDataException("LAN credentials require HTTPS.");
        return (endpoint,local.key);
    }

    private static AgentConfig[] AgentStorage(string path,AgentConfig? update=null)
    {
        var root=Path.GetDirectoryName(Path.GetDirectoryName(path))??throw new InvalidDataException();
        if(update!=null||!Directory.Exists(Path.GetDirectoryName(path)))StorageInventory.CheckOwnership(root);
        var dir=Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if(dir.Attributes.HasFlag(FileAttributes.ReparsePoint)||new FileInfo(path).LinkTarget!=null)
            throw new InvalidDataException("Use a local ECC Config folder without links.");
        AgentConfig[] saved=[];
        if(File.Exists(path)){
            var bytes=ProtectedData.Unprotect(File.ReadAllBytes(path),null,DataProtectionScope.CurrentUser);
            try{saved=JsonSerializer.Deserialize<AgentConfig[]>(bytes)??throw new JsonException();}
            finally{CryptographicOperations.ZeroMemory(bytes);}
        }
        var configs=AgentIds.Select(id=>saved.FirstOrDefault(a=>a.provider==id)??new AgentConfig(id)).ToArray();
        if(update==null)return configs;
        configs[Array.IndexOf(AgentIds,update.provider)]=update;
        var plain=JsonSerializer.SerializeToUtf8Bytes(configs);
        var temp=path+"."+Guid.NewGuid().ToString("N");
        try{
            File.WriteAllBytes(temp,ProtectedData.Protect(plain,null,DataProtectionScope.CurrentUser));
            StorageInventory.CheckOwnership(root);
            File.Move(temp,path,true);
        }finally{
            CryptographicOperations.ZeroMemory(plain);
            if(File.Exists(temp))File.Delete(temp);
        }
        return configs;
    }

    private readonly HashSet<string> agentRequests=new();
    private void AttachAgents(CoreWebView2 core,Uri home,string dataRoot,CancellationToken token,bool fixture=false)
    {
        var path=Path.Combine(dataRoot,"Config","DesktopAgents.dat");
        var verified=new Dictionary<string,long>();
        var busy=agentRequests;
        var storage=new SemaphoreSlim(1);
        // Opaque per-provider revisions cover key-only changes without hashing a secret.
        var revisions=AgentIds.ToDictionary(id=>id,_=>Guid.NewGuid().ToString("N"));
        int page=0;
        core.NavigationStarting+=(_,_)=>{page++;servers?.DisableTools();CloseAgentBrowser();};
        core.WebMessageReceived+=async(sender,e)=>{
            if(updateClosing)return;
            if(!Uri.TryCreate(e.Source,UriKind.Absolute,out var source)||
               source.GetLeftPart(UriPartial.Path)!=home.GetLeftPart(UriPartial.Path))return;
            var raw=e.WebMessageAsJson;
            if(raw.Length>100000||!raw.Contains("\"agent.request\""))return;
            int epoch=page,requestId=0;
            string area="AI Agents"; string? locked=null;
            var watch=Stopwatch.StartNew();
            void Reply(object value){
                if(epoch==page&&!token.IsCancellationRequested&&!IsDisposed)
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(value));
            }
            try{
                using var doc=JsonDocument.Parse(raw);
                var body=doc.RootElement;
                if(body.GetProperty("type").GetString()!="agent.request")return;
                requestId=body.GetProperty("requestId").GetInt32();
                var args=body.GetProperty("profile");
                string Read(string field)=>args.TryGetProperty(field,out var v)?v.GetString()?.Trim()??"":"";
                var op=Read("op");
                if(op=="Close"){servers?.DisableTools();CloseAgentBrowser();Reply(new{requestId,ok=true,result=new{}});return;}
                var id=Read("provider");
                if(op is "GrantTools" or "DisableTools" or "Inspect" or "InspectActivity" or "InspectRecording" or "Analyze" or "ReviewStop" or "CancelStop" or "ApproveStop"
                    or "RefreshPlayers" or "StopWhenEmpty" or "CheckStop" or "ReviewAction"
                    or "PreviewUpdate" or "ApproveUpdate" or "CancelUpdate" or "ReviewTask" or "ApproveTask" or "DismissTask"){
                    var owner=servers??throw new InvalidDataException("Server Control is unavailable.");
                    if(op=="DisableTools"){
                        Reply(new{requestId,ok=true,result=new{status=owner.DisableTools().Status}});
                        return;
                    }
                    if(!AgentIds.Contains(id))throw new InvalidDataException("Choose a configured API provider.");
                    area="AI Agents · "+id+" · "+op;
                    var prefix=Read("prefix");
                    if(prefix.Length is >0 and <=32&&prefix.All(c=>char.IsAsciiLetterUpper(c)||char.IsAsciiDigit(c)||c is '_' or '-'))
                        area+=" · DesktopOwner ["+prefix+"]";
                    area=DesktopTrace.Context(area,requestId,default);
                    DesktopTrace.Log("DEBUG",area,"Checking the provider grant and profile before dispatch. Attempt 1.");
                    DesktopTrace.Known("CONTEXT",area,"ECC is checking whether this desktop request is allowed. No action has run yet.");
                    if(op is not ("CancelStop" or "CancelUpdate")){
                        if(!busy.Add(id))throw new InvalidDataException("Wait for this provider's current request.");
                        locked=id;
                    }
                    async Task<string> Ask(string prompt,CancellationToken ct){
                        AgentConfig saved;
                        await storage.WaitAsync(ct);
                        try{saved=await Task.Run(()=>AgentStorage(path).Single(a=>a.provider==id),ct);}
                        finally{storage.Release();}
                        if(id is "local" or "hermes"&&AgentAddress(saved.endpoint,false)=="")
                            throw new InvalidDataException("Configure this provider's API endpoint first.");
                        using var handler=fixture?new AgentFixture():null;
                        var answer=await Task.Run(()=>AgentProviders.RunAsync(id,saved.endpoint,saved.model,saved.key,prompt,false,ct,handler,area),ct);
                        if(saved.key!="")answer=answer.Replace(saved.key,"[redacted]");
                        return answer.Length>32000?answer[..32000]:answer;
                    }
                    var outcome=op is "ReviewTask" or "ApproveTask" or "DismissTask"
                        ?await owner.AdminTask(id,prefix,op,Read("kind"),Read("id"),Read("destination"),Ask,Read("revision"))
                        :op is "PreviewUpdate" or "ApproveUpdate" or "CancelUpdate"
                        ?await owner.AgentUpdate(id,prefix,op,Read("id"),Read("revision"))
                        :op=="ReviewAction"
                        ?await owner.ReviewAction(id,prefix,Read("tool"),Ask)
                        :op=="GrantTools"
                        ?owner.GrantTools(id,prefix,Read("role"),args.TryGetProperty("allowStop",out var enabled)&&enabled.ValueKind==JsonValueKind.True,
                            args.TryGetProperty("allowUpdate",out var update)&&update.ValueKind==JsonValueKind.True,
                            args.TryGetProperty("allowFiles",out var files)&&files.ValueKind==JsonValueKind.True,
                            args.TryGetProperty("allowRecording",out var rec)&&rec.ValueKind==JsonValueKind.True)
                        :await owner.AgentTool(id,prefix,op,Read("id"),Ask,op=="InspectActivity"?args.GetProperty("page").GetInt32():1,area);
                    Reply(new{requestId,ok=true,result=outcome});
                    return;
                }
                if(op is not ("Get" or "Test" or "Chat" or "Open" or "Save" or "SaveWebsite" or "PickApp" or "LaunchApp" or "UnlinkApp" or "Website")||op!="Get"&&!AgentIds.Contains(id))
                    throw new InvalidDataException("Unknown agent operation.");
                if(op=="Get")id="";
                area=DesktopTrace.Context($"AI Agents {id} {op}",requestId,default);
                if(!busy.Add(id))throw new InvalidDataException("Wait for the current request to finish.");
                locked=id;
                DesktopTrace.Log("DEBUG",area,"Reading protected desktop connection settings.");
                if(op is "PickApp" or "LaunchApp" or "UnlinkApp" or "Website"){
                    if(fixture||args.EnumerateObject().Any(p=>p.Name is not ("op" or "provider")))
                        throw new InvalidDataException("Select the application or site from the local desktop.");
                    var result=await AgentShortcut(path,id,op,()=>epoch==page&&!token.IsCancellationRequested,token);
                    Reply(new{requestId,ok=true,result});
                    DesktopTrace.Log("CONTEXT",area,"Finished the local shortcut request without sending API credentials.");
                    return;
                }
                AgentConfig[] configs;
                AgentConfig config;
                Dictionary<string,string> observed;
                string text="";
                await storage.WaitAsync(token);
                try{
                    configs=await Task.Run(()=>AgentStorage(path),token);
                    config=configs.FirstOrDefault(a=>a.provider==id)??new AgentConfig("");
                    if(op=="Save"&&args.TryGetProperty("expectedRevision",out var expected)&&expected.GetString()!=revisions[id])
                        throw new InvalidDataException("Provider settings changed. Reload before saving.");
                    if(op=="SaveWebsite"){
                        if(id is not ("local" or "hermes")||!args.TryGetProperty("webUrl",out _))
                            throw new InvalidDataException("Choose a Hermes or Local LLM web interface.");
                        config=config with {webUrl=AgentAddress(Read("webUrl"),true)};
                        configs=await Task.Run(()=>AgentStorage(path,config),token);
                    }else if(op=="Save"){
                        bool local=id is "local" or "hermes";
                        var endpoint=local?AgentAddress(Read("endpoint"),false):"";
                        var web=local&&args.TryGetProperty("webUrl",out _)?AgentAddress(Read("webUrl"),true):config.webUrl;
                        var model=Read("model");
                        var key=Read("key");
                        if(key==""&&!(args.TryGetProperty("clearKey",out var clear)&&clear.GetBoolean())){
                            if(config.key!=""&&endpoint!=config.endpoint)
                                throw new InvalidDataException("Replace or clear the stored key when changing the API address.");
                            key=config.key;
                        }
                        if(model.Length>128||model.Any(char.IsControl)||key.Length>4096||key.Any(c=>c<'!'||c>'~'))
                            throw new InvalidDataException("Check the model name and key format.");
                        if(local&&key!=""&&(endpoint==""||new Uri(endpoint) is {IsLoopback:false,Scheme:"http"}))
                            throw new InvalidDataException("Use HTTPS or loopback for an API key.");
                        config=new(id,endpoint,web,model,key);
                        configs=await Task.Run(()=>AgentStorage(path,config),token);
                        verified.Remove(id);
                    }
                    if(op is "Save" or "SaveWebsite"){
                        servers?.DisableTools();
                        revisions[id]=Guid.NewGuid().ToString("N");
                    }
                    observed=new(revisions);
                }finally{storage.Release();}
                if(epoch!=page)return;
                if(op=="Open"){
                    if(id is not ("local" or "hermes")||config.webUrl=="")throw new InvalidDataException("Save a local web address first.");
                    await OpenAgentBrowser(id,new Uri(AgentAddress(config.webUrl,true)),token);
                }
                if(op is "Test" or "Chat"){
                    var prompt=Read("prompt");
                    if(prompt.Length>8000)throw new InvalidDataException("Messages are limited to 8000 characters.");
                    if(id is "local" or "hermes" && AgentAddress(config.endpoint,false)=="")
                        throw new InvalidDataException("Set an API address first.");
                    verified.Remove(id);
                    using var handler=fixture?new AgentFixture():null;
                    text=await Task.Run(()=>AgentProviders.RunAsync(id,config.endpoint,config.model,config.key,prompt,op=="Test",token,handler,area),token);
                    if(config.key!="")text=text.Replace(config.key,"[redacted]");
                    if(text.Length>32000)text=text[..32000]+"\n[Response truncated]";
                    verified[id]=Stopwatch.GetTimestamp();
                }
                var apps=await Task.Run(()=>AgentAppNames(path,area),token);
                var providers=configs.Where(a=>op=="Get"||id==a.provider).Select(a=>new{
                    a.provider,a.endpoint,a.webUrl,a.model,hasKey=a.key!="",revision=observed[a.provider],appName=apps[a.provider],
                    status=verified.TryGetValue(a.provider,out var at)?
                        Stopwatch.GetElapsedTime(at).TotalMinutes<5?"Verified":"Recheck":
                        a.endpoint+a.webUrl+a.key==""?"Not configured":"Configured"
                });
                Reply(new{requestId,ok=true,result=new{providers,text}});
                DesktopTrace.Log("CONTEXT",area,"Completed desktop request. Message content and credentials excluded.");
            }catch(Exception ex)when(!token.IsCancellationRequested){
                var error=ex is InvalidDataException?ex.Message:"Could not complete the agent request. Check the connection and Windows account.";
                if(!AgentProviders.Reported(ex)){
                    if(ex is InvalidDataException && error is AgentObservation.InvalidSnapshot or AgentObservation.DuplicateProfile){
                        DesktopTrace.Known("CONTEXT",area,"ECC could not prepare the profile summary. No provider request was sent.");
                        DesktopTrace.MonitorError(area,error+" No profile summary was sent.");
                    }else DesktopTrace.Log("ERROR",area,$"Request failed ({ex.GetType().Name}). "+error);
                }
                Reply(new{requestId,ok=false,error,reported=true});
            }catch(Exception)when(token.IsCancellationRequested){}
            finally{
                if(locked!=null)busy.Remove(locked);
                DesktopTrace.Log("PERF",area,"Desktop agent request duration",watch.Elapsed.TotalMilliseconds);
            }
        };
    }

    private sealed class AgentFixture:HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token)
        {
            string json=request.Method==HttpMethod.Get?
                """{"models":[{"name":"fixture"}],"data":[{"id":"fixture"}]}""":
                """{"message":{"content":"offline response"},"choices":[{"message":{"content":"offline response"}}],"content":[{"type":"text","text":"offline response"}],"output":[{"type":"message","content":[{"type":"output_text","text":"offline response"}]}]}""";
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK){Content=new StringContent(json)});
        }
    }
}
