using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    private readonly SemaphoreSlim toolSlots=new(3);
    private readonly Dictionary<string,(string Path,string Digest,int Page,long When)> pzImports=new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string,(string Path,string Token,int Page,long When)> jarImports=new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string,(string Item,string Id,int Page,long When)> pzReviews=new(StringComparer.OrdinalIgnoreCase);
    private readonly object curseKeyLock=new();
    // Only the desktop host reads the saved override. An empty override allows
    // the existing per-profile and global settings to take effect.
    private string CurseKey(string action,string? value=null){
        lock(curseKeyLock){
            var dir=Directory.CreateDirectory(Path.Combine(dataRoot,"Config"));
            var path=Path.Combine(dir.FullName,"DesktopCurseForge.dat");
            var file=new FileInfo(path);
            if(dir.Attributes.HasFlag(FileAttributes.ReparsePoint)||file.LinkTarget!=null)
                throw new InvalidDataException();
            if(action=="Clear"){File.Delete(path);return "";}
            if(action=="Save"){
                if(string.IsNullOrWhiteSpace(value)||value.Length>512||value.Any(c=>c<'!'||c>'~'))
                    throw new InvalidDataException();
                var plain=Encoding.UTF8.GetBytes(value);
                var temp=path+"."+Guid.NewGuid().ToString("N");
                try{
                    File.WriteAllBytes(temp,ProtectedData.Protect(plain,null,DataProtectionScope.CurrentUser));
                    var verify=ProtectedData.Unprotect(File.ReadAllBytes(temp),null,DataProtectionScope.CurrentUser);
                    try{if(!CryptographicOperations.FixedTimeEquals(plain,verify))throw new InvalidDataException();}
                    finally{CryptographicOperations.ZeroMemory(verify);}
                    File.Move(temp,path,true);
                    return value;
                }finally{
                    CryptographicOperations.ZeroMemory(plain);
                    if(File.Exists(temp))File.Delete(temp);
                }
            }
            if(action!="Read"||file.Exists&&file.Length>8192)throw new InvalidDataException();
            if(!file.Exists)return "";
            var bytes=ProtectedData.Unprotect(File.ReadAllBytes(path),null,DataProtectionScope.CurrentUser);
            try{return Encoding.UTF8.GetString(bytes);}
            finally{CryptographicOperations.ZeroMemory(bytes);}
        }
    }
    internal static bool CursePage(string? url)=>url!=null&&Regex.IsMatch(url,
        @"\Ahttps://www\.curseforge\.com/hytale/(?:server-mods|mods)(?:/[a-zA-Z0-9_-]{1,160})?/?\z");
    private readonly HashSet<string> updating=new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> running=new(StringComparer.OrdinalIgnoreCase);
    private static bool DeviceLink(string? url)=>url!=null && Regex.IsMatch(url,
        @"\Ahttps://(?:oauth\.accounts\.hytale\.com/oauth2/device/verify|accounts\.hytale\.com/device)(?:\?user_code=[A-Za-z0-9-]{4,32})?\z");

    private readonly Dictionary<string,EventWaitHandle> hytaleJobs=new();
    private readonly Dictionary<string,(string Prefix,EventWaitHandle Ready)> stagedUpdates=new();
    private async Task HandleTool(CoreWebView2 core, JsonElement body, int generation, IEnumerable<object>? additionalObjects=null)
    {
        var clock=Stopwatch.StartNew();
        int id=0;
        string area="Game tools",prefix="";
        bool locked=false,sharedLease=false;
        string? job=null;
        EventWaitHandle? cancel=null;
        string response;
        try
        {
            string type=body.GetProperty("type").GetString()!;
            if(type=="tools.staged"){
                var key=body.GetProperty("job").GetString()??"";
                if(stagedUpdates.TryGetValue(key,out var update)&&!running.Contains(update.Prefix)&&
                   !LostWorker&&!Exiting&&!PausedForRecovery&&updating.Contains(update.Prefix)){
                    update.Ready.Set();
                    DesktopTrace.Log("CONTEXT","Hytale","Server shutdown confirmed. The installer will recheck the local process before applying staged files.");
                }else if(hytaleJobs.TryGetValue(key,out var interrupted))interrupted.Set();
                return;
            }
            if(type=="tools.cancel"){
                if(hytaleJobs.TryGetValue(body.GetProperty("job").GetString()??"",out var handle)){
                    handle.Set();
                    DesktopTrace.Log("CONTEXT","Game tools","Cooperative cancellation requested.");
                }
                return;
            }
            if(type=="tools.device"){
                const string login="Hytale device login";
                DesktopTrace.Log("DEBUG",login,"Checking the approval address against the official Hytale endpoints.");
                try{
                    string? url=body.GetProperty("url").GetString();
                    if(!DeviceLink(url))throw new InvalidDataException();
                    DesktopTrace.Log("CONTEXT",login,"Requesting the default browser. Keep ECC open until the server or downloader confirms approval.");
                    await Task.Run(()=>Process.Start(new ProcessStartInfo(url!){UseShellExecute=true})?.Dispose(),shutdown);
                }catch(Exception failure) when(!shutdown.IsCancellationRequested){
                    DesktopTrace.Log("ERROR",login,"Could not open the approval page ("+failure.GetType().Name+"). Check the default browser or request a fresh login.");
                    if(page==generation)core.PostWebMessageAsJson(JsonSerializer.Serialize(new {type="tools.deviceFailed"}));
                }finally{
                    DesktopTrace.Log("PERF",login,"Browser handoff including address validation",clock.Elapsed.TotalMilliseconds);
                }
                return;
            }
            id=body.GetProperty("requestId").GetInt32();
            var payload=body.GetProperty("profile");
            if(type=="tools.key"){
                area="CurseForge credentials";
                DesktopTrace.Log("DEBUG",area,"Checking the protected desktop key setting.");
                try{
                    var action=payload.GetProperty("action").GetString()!;
                    var value=action=="Save"?payload.GetProperty("value").GetString():null;
                    if(action=="Test"){
                        var key=await Task.Run(()=>CurseKey("Read"),shutdown);
                        string message;
                        bool accepted=false;
                        if(key.Length==0)message="Save a protected override first. This test does not use profile or legacy keys.";
                        else try{
                            using var http=new System.Net.Http.HttpClient(new System.Net.Http.HttpClientHandler{AllowAutoRedirect=false,UseCookies=false}){Timeout=TimeSpan.FromSeconds(8)};
                            using var probe=new System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Get,"https://api.curseforge.com/v1/games/432");
                            probe.Headers.Add("x-api-key",key);
                            using var reply=await http.SendAsync(probe,System.Net.Http.HttpCompletionOption.ResponseHeadersRead,shutdown);
                            accepted=reply.StatusCode==System.Net.HttpStatusCode.OK;
                            message=(int)reply.StatusCode switch{
                                200=>"CurseForge accepted the saved key. Individual files may still restrict downloads.",
                                401 or 403=>"CurseForge refused the key. Check its status and permissions.",
                                429=>"CurseForge rate limit reached. Try later.",
                                _=>"CurseForge did not confirm access. Check service availability."};
                        }catch(Exception ex) when(ex is System.Net.Http.HttpRequestException or OperationCanceledException or FormatException){
                            message="Unable to reach CurseForge. Check network access and retry.";
                        }
                        DesktopTrace.Log("CONTEXT",area,"Checked the saved desktop override only. No settings changed.");
                        DesktopTrace.Log(accepted?"DEBUG":"ERROR",area,message);
                        if(generation==page&&!shutdown.IsCancellationRequested)core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=true,configured=key.Length>0,message}));
                        return;
                    }
                    var configured=await Task.Run(()=>CurseKey(action,value).Length>0,shutdown);
                    DesktopTrace.Log("CONTEXT",area,configured?"A Windows-protected override is configured.":"The worker will use profile or global credentials.");
                    if(generation==page)core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=true,configured}));
                }catch(Exception){
                    DesktopTrace.Log("ERROR",area,"Could not access the protected key. Check the current Windows user and Config folder.");
                    if(generation==page)core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Could not access the protected key. Check the Windows account, key format and Config folder."}));
                }finally{DesktopTrace.Log("PERF",area,"Protected credential operation",clock.Elapsed.TotalMilliseconds);}
                return;
            }
            prefix=payload.GetProperty("prefix").GetString()!;
            bool catalog=type=="tools.catalog";
            if(!catalog && type!="tools.game")throw new InvalidDataException();
            string op=catalog?"Catalog":payload.GetProperty("operation").GetString()!;
            if(op is not ("Catalog" or "Inspect" or "Hytale" or "FikaPreference" or "PzMod" or "SptMod" or "Mod" or "LocalMods"))throw new InvalidDataException();
            string part=op is "Hytale" or "PzMod" or "SptMod" or "Mod" or "LocalMods"?payload.GetProperty("op").GetString()!:"";
            if(op=="LocalMods"){
                if(part is not ("List" or "Adopt" or "Disable" or "Enable" or "Remove" or "Restore") ||
                    payload.EnumerateObject().Any(k=>k.Name is not ("prefix" or "profileRevision" or "operation" or "op" or "keys" or "confirmed")) ||
                    (part!="List" && (!payload.GetProperty("confirmed").GetBoolean() ||
                        payload.GetProperty("keys").GetArrayLength() is <1 or >512)))throw new InvalidDataException();
            }
            if(op=="Mod"&&part is not ("History" or "Restore" or "Search" or "Identify" or "Versions" or "Plan" or "Apply" or "Manage"))throw new InvalidDataException();
            if(op=="SptMod"&&part is not ("Search" or "Versions" or "Download" or "PreviewInstall" or "Install" or "List" or "Enable" or "Disable" or "Website"))throw new InvalidDataException();
            if(op=="PzMod"&&part is not ("Workshop" or "Enable" or "Disable" or "Uninstall" or "Search" or "Metadata" or "Details" or "Add" or "PreviewImport" or "Import"))throw new InvalidDataException();
            if(part.Length>36 || !part.All(char.IsAsciiLetter))throw new InvalidDataException();
            bool repair=catalog && payload.TryGetProperty("imageAction",out var imageAction) && imageAction.GetString()=="repair";
            if(repair)part="Image repair";
            bool write=op=="FikaPreference" || op=="Hytale" && part is not ("Files" or "DownloaderAuthStatus" or "Conflicts" or "Search" or "Folder" or "ModFolder" or "OpenSelected" or "Configs" or "ModPage" or "MoreMods");
            string input=payload.GetRawText();
            string? jarSource=null;
            if(op=="Mod"){
                // Paths come exclusively from the desktop WebView's file objects.
                // Apply can only reuse the local source that produced this exact plan.
                if(payload.EnumerateObject().Any(p=>p.Name.Equals("localJar",StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidDataException();
                if(part is "Plan" or "Apply" && payload.TryGetProperty("manual",out var manual)&&manual.ValueKind==JsonValueKind.True){
                    if(part=="Plan"){
                        jarImports.Remove(prefix);
                        var files=additionalObjects?.OfType<CoreWebView2File>().Take(2).ToArray();
                        if(files?.Length!=1||!Path.IsPathFullyQualified(files[0].Path)||
                           !files[0].Path.EndsWith(".jar",StringComparison.OrdinalIgnoreCase)){
                            core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Choose one local JAR from the publisher to review."}));
                            return;
                        }
                        jarSource=files[0].Path;
                    }else{
                        if(!jarImports.TryGetValue(prefix,out var selected)||selected.Page!=page||
                           Stopwatch.GetElapsedTime(selected.When)>TimeSpan.FromMinutes(30)||
                           selected.Token!=payload.GetProperty("token").GetString()){
                            core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Choose the publisher JAR again and review the current release."}));
                            return;
                        }
                        jarSource=selected.Path;
                    }
                }
            }
            if(op=="PzMod"&&part=="Add"){
                if(!pzReviews.TryGetValue(prefix,out var reviewed)||reviewed.Page!=page||
                    Stopwatch.GetElapsedTime(reviewed.When)>TimeSpan.FromMinutes(10)||
                    reviewed.Id!=payload.GetProperty("workshopId").GetString()){
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Reopen Workshop details to refresh the selected mod."}));
                    return;
                }
                var args=System.Text.Json.Nodes.JsonNode.Parse(input)!.AsObject();
                if(args.Any(pair=>pair.Key.Equals("reviewedItem",StringComparison.OrdinalIgnoreCase)))throw new InvalidDataException();
                args["reviewedItem"]=System.Text.Json.Nodes.JsonNode.Parse(reviewed.Item);
                input=args.ToJsonString();
            }
            string? pzSource=null;
            if(op=="PzMod"&&part is "PreviewImport" or "Import"){
                var args=System.Text.Json.Nodes.JsonNode.Parse(input)!.AsObject();
                if(args.Any(pair=>pair.Key.Equals("importPath",StringComparison.OrdinalIgnoreCase)))throw new InvalidDataException();
                if(part=="PreviewImport"){
                    pzImports.Remove(prefix);
                    if(payload.TryGetProperty("pickFolder",out var choose)&&choose.ValueKind==JsonValueKind.True){
                        await Task.Yield();
                        if(generation!=page||shutdown.IsCancellationRequested)return;
                        using var picker=new FolderBrowserDialog{Description="Select an extracted Project Zomboid mod folder",UseDescriptionForTitle=true,ShowNewFolderButton=false};
                        if(picker.ShowDialog()!=DialogResult.OK){
                            if(generation==page)core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=true,result=new {cancelled=true}}));
                            return;
                        }
                        pzSource=picker.SelectedPath;
                    }else{
                        var selected=additionalObjects?.OfType<CoreWebView2File>().Select(f=>f.Path).ToArray()??[];
                        if(selected.Length!=1)throw new InvalidDataException();
                        pzSource=selected[0];
                    }
                }else{
                    if(!pzImports.TryGetValue(prefix,out var approved)||approved.Page!=page||
                        Stopwatch.GetElapsedTime(approved.When)>TimeSpan.FromMinutes(30)||
                        approved.Digest!=payload.GetProperty("importHash").GetString()){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Choose the mod again to refresh its preview."}));
                        return;
                    }
                    pzSource=approved.Path;
                }
                args["importPath"]=pzSource;
                input=args.ToJsonString();
            }
            if(((op=="SptMod" && part is "Install" or "PreviewInstall") || (op=="Mod" && part is "Apply" or "Plan")) && payload.TryGetProperty("job",out var installToken)){
                job=Guid.ParseExact(installToken.GetString()!,"D").ToString();
                if(hytaleJobs.ContainsKey(job))throw new InvalidDataException();
                cancel=new EventWaitHandle(false,EventResetMode.ManualReset,@"Local\ECC-Mod-"+job);
                hytaleJobs.Add(job,cancel);
            }
            if(op=="Hytale"){
                var args=System.Text.Json.Nodes.JsonNode.Parse(input)!.AsObject();
                args.Remove("paths");
                if(part=="Add"){
                    var selected=additionalObjects?.OfType<CoreWebView2File>().Select(f=>f.Path).ToArray()??[];
                    if(selected.Length is <1 or >64 || selected.Any(x=>!x.EndsWith(".jar",StringComparison.OrdinalIgnoreCase)))throw new InvalidDataException();
                    args["paths"]=JsonSerializer.SerializeToNode(selected);
                }
                if(payload.TryGetProperty("job",out var token)){
                    job=Guid.ParseExact(token.GetString()!,"D").ToString();
                    if(hytaleJobs.ContainsKey(job))throw new InvalidDataException();
                    cancel=new EventWaitHandle(false,EventResetMode.ManualReset,@"Local\ECC-Hytale-"+job);
                    hytaleJobs.Add(job,cancel);
                }
                input=args.ToJsonString();
            }
            area=DesktopTrace.Context(("Game tools · "+op+" "+part).TrimEnd(),id,payload);
            bool stageRunning=part=="ServerUpdate" && payload.TryGetProperty("stageRunning",out var stage) && stage.ValueKind==JsonValueKind.True;
            sharedLease=op=="LocalMods"&&part!="List" || op=="Mod"&&part is "Apply" or "Restore" or "Manage" ||
                op=="SptMod"&&part is "Install" or "Enable" or "Disable" ||
                op=="PzMod"&&part is "Enable" or "Disable" or "Uninstall" or "Add" or "Import" ||
                op=="Hytale"&&part is "Toggle" or "Notes" or "Add" or "Delete" or "Link" or "CheckMods" or "UpdateMod";
            if(sharedLease){
                if(payload.EnumerateObject().Any(p=>p.Name.Equals("activeProfiles",StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidDataException();
                if(LostWorker||PausedForRecovery||!BeginProfileChange(prefix,true)){
                    DesktopTrace.Log("WARN",area,"Refused a change while the server or another operation was active.");
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Stop the server and finish pending operations or recovery before changing mods."}));
                    return;
                }
                locked=true;
                // Only the host can name active owners. Keep the start reservation
                // through the worker's folder checks and the complete mutation.
                var command=System.Text.Json.Nodes.JsonNode.Parse(input)!.AsObject();
                command["activeProfiles"]=JsonSerializer.SerializeToNode(ConfigOwners());
                input=command.ToJsonString();
            }else if(write){
                if(MaintenanceBusy || pending!=0 || running.Contains(prefix)!=stageRunning || failed || (stageRunning&&(job==null||Exiting||PausedForRecovery)) || !updating.Add(prefix)){
                    DesktopTrace.Log("WARN",area,"Refused a change while the server or another operation was active.");
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Stop the server and wait for pending operations before changing files."}));
                    return;
                }
                locked=true;
                if(stageRunning)stagedUpdates.Add(job!, (prefix,new EventWaitHandle(false,EventResetMode.ManualReset,@"Local\ECC-Staged-"+job)));
            }
            DesktopTrace.Log("DEBUG",area,"Queued a local tool worker. Server output remains on its own channel.");
            await toolSlots.WaitAsync(shutdown);
            try{
                if(generation!=page)return;
                var waited=clock.ElapsedMilliseconds;
                var progress=new Progress<string>(json=>{
                    if(generation==page&&!shutdown.IsCancellationRequested)core.PostWebMessageAsJson(json);
                });

                response=await Task.Run(async ()=>{
                    if((op=="Hytale"&&part is "Search" or "Link" or "CheckMods" or "UpdateMod")||
                       (op=="Mod"&&part is "Search" or "Identify" or "Versions" or "Plan" or "Apply")){
                        var request=System.Text.Json.Nodes.JsonNode.Parse(input)!.AsObject();
                        request["desktopApiKey"]=CurseKey("Read");
                        if(jarSource!=null)request["localJar"]=jarSource;
                        input=request.ToJsonString();
                    }
                    return await RunTool(catalog,repair,op,input,id,area,progress);
                },shutdown);
                if(generation==page&&jarSource!=null){
                    using var answer=JsonDocument.Parse(response);
                    var rootElement=answer.RootElement;
                    if(rootElement.GetProperty("ok").GetBoolean()){
                        var result=rootElement.GetProperty("result");
                        if(part=="Plan"&&result.TryGetProperty("plan",out var plan)&&plan.GetProperty("ok").GetBoolean()&&
                           plan.GetProperty("token").GetString() is { Length:64 } planToken)
                            jarImports[prefix]=(jarSource,planToken,page,Stopwatch.GetTimestamp());
                        if(part=="Apply")jarImports.Remove(prefix);
                    }
                }
                if(generation==page&&op=="SptMod"&&part=="Website"){
                    using var answer=JsonDocument.Parse(response);
                    if(answer.RootElement.GetProperty("ok").GetBoolean())
                        await Task.Run(()=>Process.Start(new ProcessStartInfo("https://sp-mod.com/mods"){UseShellExecute=true})?.Dispose(),shutdown);
                }
                if(generation==page&&op=="PzMod"&&part=="Details"){
                    using var reply=JsonDocument.Parse(response);
                    if(reply.RootElement.GetProperty("ok").GetBoolean()){
                        var item=reply.RootElement.GetProperty("result").GetProperty("item");
                        pzReviews[prefix]=(item.GetRawText(),item.GetProperty("workshopId").GetString()!,page,Stopwatch.GetTimestamp());
                    }
                }
                if(generation==page&&op=="PzMod"&&part is "PreviewImport" or "Import"){
                    using var reply=JsonDocument.Parse(response);
                    if(reply.RootElement.GetProperty("ok").GetBoolean()){
                        if(part=="Import")pzImports.Remove(prefix);
                        else pzImports[prefix]=(pzSource!,reply.RootElement.GetProperty("result").GetProperty("item").GetProperty("importHash").GetString()!,page,Stopwatch.GetTimestamp());
                    }
                }
                if(generation==page&&op=="PzMod"&&part=="Workshop"){
                    using var reply=JsonDocument.Parse(response);
                    if(reply.RootElement.GetProperty("ok").GetBoolean()){
                        var url=reply.RootElement.GetProperty("result").GetProperty("openUrl").GetString();
                        if(!Regex.IsMatch(url??"",@"\Ahttps://steamcommunity\.com/sharedfiles/filedetails/\?id=[1-9][0-9]{0,19}\z"))throw new InvalidDataException();
                        await Task.Run(()=>Process.Start(new ProcessStartInfo(url!){UseShellExecute=true})?.Dispose(),shutdown);
                    }
                }
                if(generation==page&&op=="Hytale"&&part is "ModPage" or "MoreMods"){
                    using var reply=JsonDocument.Parse(response);
                    if(reply.RootElement.GetProperty("ok").GetBoolean()){
                        var url=reply.RootElement.GetProperty("result").GetProperty("openUrl").GetString();
                        if(!CursePage(url))throw new InvalidDataException();
                        await Task.Run(()=>Process.Start(new ProcessStartInfo(url!){UseShellExecute=true})?.Dispose(),shutdown);
                        DesktopTrace.Log("CONTEXT",area,"Opened the requested CurseForge Hytale page.");
                    }
                }
                DesktopTrace.Log("PERF",area,$"Waited {waited} ms for a tool slot. Total worker time including queue",clock.Elapsed.TotalMilliseconds);
            }finally{toolSlots.Release();}
        }catch(Exception ex){
            if(shutdown.IsCancellationRequested)return;
            DesktopTrace.Log("ERROR",area,"Game tool failed ("+ex.GetType().Name+"). Check the profile, files and permissions.",clock.Elapsed.TotalMilliseconds);
            if(id==0)return;
            response=JsonSerializer.Serialize(new {requestId=id,ok=false,error="Tool interrupted. Check local files and the profile before retrying."});
        }finally{
            if(cancel!=null){
                if(stagedUpdates.Remove(job!,out var update))update.Ready.Dispose();
                hytaleJobs.Remove(job!);cancel.Dispose();
            }
            if(locked){
                if(sharedLease)EndProfileChange(prefix);
                else updating.Remove(prefix);
            }
        }
        if(page==generation && !shutdown.IsCancellationRequested)core.PostWebMessageAsJson(response);
    }

    private async Task<string> RunTool(bool catalog,bool repair,string op,string input,int id,string area,IProgress<string> progress)
    {
        var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"))
        {
            UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=dataRoot,
            RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true,
            StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8
        };
        info.Environment.Remove("PSModulePath");
        foreach(string arg in new[]{"-NoLogo","-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",
            Path.Combine(root,"Desktop",catalog?"CommandCatalog.ps1":"GameToolsBridge.ps1"),"-Root",dataRoot})info.ArgumentList.Add(arg);
        using var process=Process.Start(info)??throw new IOException();
        using var cutoff=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
        // Device approval, retry, transfer and managed shutdown each have their
        // own worker deadline. Give each validated Hytale stage a fresh idle window.
        var idleLimit=op is "Hytale" or "Inspect" or "PzMod" or "SptMod" or "Mod" or "LocalMods"||repair?TimeSpan.FromMinutes(38):TimeSpan.FromSeconds(75);
        cutoff.CancelAfter(idleLimit);
        try{
            var errors=process.StandardError.BaseStream.CopyToAsync(Stream.Null);
            await process.StandardInput.WriteAsync(input.AsMemory(),cutoff.Token);
            process.StandardInput.Close();
            string? final=null;
            while(await process.StandardOutput.ReadLineAsync(cutoff.Token) is string line){
                if(catalog && line.StartsWith("ECC-IMAGE:",StringComparison.Ordinal)){
                    using var packet=JsonDocument.Parse(line.AsMemory(10));
                    progress.Report(JsonSerializer.Serialize(new {requestId=id,progress=packet.RootElement}));
                }else if(op is "SptMod" or "Mod" && line.StartsWith("ECC-STAGE:",StringComparison.Ordinal)){
                    var stage=line.Substring(10);
                    if(!Regex.IsMatch(stage,@"\A(?:Staging bytes|Preparing files|Downloading files) [0-9]{1,12}/[0-9]{1,12}\z"))continue;
                    cutoff.CancelAfter(idleLimit);
                    progress.Report(JsonSerializer.Serialize(new {requestId=id,progress=new{stage}}));
                }else if(op=="Hytale" && line.StartsWith("ECC-STAGE:",StringComparison.Ordinal)){
                    var stage=line.Substring(10);
                    // Live Logs receive only known worker labels and bounded counters.
                    if(!Regex.IsMatch(stage,@"\A(?:Starting Hytale downloader|Extracting verified package|Installing verified files|Verified files installed|Reading installed mods|Reading Hytale mod metadata|Checking linked mods|Downloading package|Downloader progress|Checking downloader login|Downloader login confirmed|Checking server version|Downloading server package|Checking downloader version|Package staged\. Waiting for managed shutdown)(?: [0-9]{1,19}/[0-9]{1,19})?\z"))continue;
                    cutoff.CancelAfter(idleLimit);
                    progress.Report(JsonSerializer.Serialize(new {requestId=id,progress=new{stage}}));
                    DesktopTrace.Log("DEBUG",area,stage);
                }else if(op=="Hytale" && line.StartsWith("ECC-AUTH:",StringComparison.Ordinal)){
                    using var auth=JsonDocument.Parse(line.AsMemory(9));
                    var url=auth.RootElement.GetProperty("url").GetString();
                    var code=auth.RootElement.GetProperty("code").GetString();
                    if(!DeviceLink(url)||!Regex.IsMatch(code??"", @"\A[A-Za-z0-9-]{4,32}\z")||
                        (url!.Contains('?')&&!url.EndsWith("?user_code="+code,StringComparison.Ordinal))){
                        DesktopTrace.Log("ERROR",area,"Rejected an invalid downloader approval address or mismatched code.");
                        return JsonSerializer.Serialize(new {requestId=id,ok=false,error="Invalid downloader approval link or code. Update the downloader and request a fresh login."});
                    }
                    cutoff.CancelAfter(idleLimit);
                    progress.Report(JsonSerializer.Serialize(new {requestId=id,progress=new{url,code}}));
                    DesktopTrace.Log("CONTEXT",area,"Downloader is waiting for device approval.");
                }else if(line.StartsWith('{'))final=line;
            }
            await process.WaitForExitAsync(cutoff.Token);
            await errors;
            using var reply=JsonDocument.Parse(final??throw new InvalidDataException());
            var result=reply.RootElement;
            var diagnosis=DesktopTrace.Worker(result,area,catalog?"CommandCatalog.ps1":"GameToolsBridge.ps1");
            if(!result.GetProperty("ok").GetBoolean()){
                var error=diagnosis??result.GetProperty("error").GetString();
                if(catalog && diagnosis==null){
                    // Only host-owned text can enter the unredacted incident stream.
                    diagnosis=result.TryGetProperty("typesFailure",out var kind)?kind.GetString() switch {
                        "missing"=>"CommandCatalog.ps1 could not find Ecc.ProfileTypes.dll. Restore it from the matching ECC package and reopen Commands to verify the list.",
                        "denied"=>"Windows denied access to Ecc.ProfileTypes.dll. Check read permission for ECC and reopen Commands to verify the list.",
                        _=>"CommandCatalog.ps1 could not load Ecc.ProfileTypes.dll. Restore the matching ECC package and reopen Commands to verify the list."
                    }:error switch {
                        "The profile changed. Reload before opening its commands."=>"The selected profile changed. Reload the profile and reopen Commands to verify its current catalog.",
                        "The selected profile was not found."=>"The selected profile was not found. Open Profiles and confirm the saved profile before reopening Commands.",
                        "Invalid catalog selection."=>"Invalid catalog selection. Reopen Commands and choose a tab with a search of at most 128 characters.",
                        _=>null
                    };
                    if(diagnosis!=null){DesktopTrace.MonitorError(area,diagnosis);error=diagnosis;}
                }
                if(diagnosis==null)DesktopTrace.Log("ERROR",area,error??"Tool request rejected.");
                return JsonSerializer.Serialize(new {requestId=id,ok=false,error,reported=true});
            }
            if(process.ExitCode!=0)throw new IOException();
            DesktopTrace.Log("CONTEXT",area,"The local game tool completed.");
            return JsonSerializer.Serialize(new {requestId=id,ok=true,result=result.GetProperty("result")});
        }finally{if(!process.HasExited)process.Kill(true);}
    }
}
