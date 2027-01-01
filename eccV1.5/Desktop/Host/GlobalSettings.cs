using Microsoft.Web.WebView2.Core;
using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private EccUpdates? updates;
    private readonly StorageInventory storageInventory=new();
    private int pendingWrites;
    private bool savingSettings=>pendingWrites!=0;
    private bool pendingSettings, diagnosticsBusy;
    private static string CheckDownloadsDirectory(string path)
    {
        if(path.Length<=3 || !char.IsAsciiLetter(path[0]) || path[1]!=':' || path[2]!='\\' ||
           path.AsSpan(3).Contains(':') || Path.GetFullPath(path)!=path)throw new InvalidDataException();
        DiagnosticExports.Check(path);
        if(!Directory.Exists(path))throw new DirectoryNotFoundException();
        return path;
    }

    private static ProcessStartInfo DownloadsExplorer(JsonElement reply)
    {
        if(!reply.GetProperty("ok").GetBoolean())throw new InvalidDataException();
        var folder=CheckDownloadsDirectory(reply.GetProperty("result").GetProperty("path").GetString()??"");
        var explorer=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),"explorer.exe");
        return new ProcessStartInfo(explorer){UseShellExecute=false,ArgumentList={folder}};
    }
    // Preserve the last applied preference when update preparation temporarily stops capture.
    private sealed record MonitorPreferences(int PollSeconds,bool MonitorAi,bool Debug,bool Recording);
    private volatile MonitorPreferences? monitorPreferences;
    private object? OwnerSettingsSummary()=>monitorPreferences is {} prefs?new {
        pollSeconds=prefs.PollSeconds,monitorAi=prefs.MonitorAi,debug=prefs.Debug,
        recordingPreference=prefs.Recording,recording=telemetry?.RecordingSummary
    }:null;
    // Each process touches one local snapshot. No WebView HTTP routes or server worker locks.
    private void AttachSettings(CoreWebView2 core, Uri home, string dataRoot, CancellationToken token)
    {
        var exports = new DiagnosticExports(dataRoot);
        var history = new HistoryMaintenance(dataRoot);
        var gate = new SemaphoreSlim(1);
        var updater = updates = new EccUpdates(dataRoot, token);
        bool pickingUpdate = false;
        bool choosingFolder = false;
        int generation = 0;
        var jobs=new Dictionary<Guid,CancellationTokenSource>();
        core.NavigationStarting += (_, _) => {
            generation++;pendingSettings=false;
            history=new HistoryMaintenance(dataRoot); // Review tickets belong to one page.
            foreach(var job in jobs.Values)job.Cancel();
        };
        core.WebMessageReceived += async (_, e) =>
        {
            if(updateClosing)return;
            if (!Uri.TryCreate(e.Source, UriKind.Absolute, out var source) ||
                source.GetLeftPart(UriPartial.Path) != home.GetLeftPart(UriPartial.Path)) return;
            string raw = e.WebMessageAsJson;
            if(raw is "{\"type\":\"settings.draft\",\"pending\":true}" or "{\"type\":\"settings.draft\",\"pending\":false}"){
                pendingSettings=raw.EndsWith("true}",StringComparison.Ordinal);
                return;
            }
            if (raw.Length > 65536 || !raw.Contains("\"settings.request\"", StringComparison.Ordinal)) return;
            var timer = Stopwatch.StartNew();
            int page = generation, requestId = 0;
            string area = "Global Settings";
            bool health=false,write=false;
            string response;
            try
            {
                using var message = JsonDocument.Parse(raw);
                var body = message.RootElement;
                if (body.GetProperty("type").GetString() != "settings.request") return;
                requestId = body.GetProperty("requestId").GetInt32();
                var input = body.GetProperty("profile");
                var op = input.GetProperty("op").GetString()??throw new InvalidDataException();
                area=DesktopTrace.Context("Global Settings",requestId,default);

                if(op is "PickDownloads" or "OpenDownloads" or "PickDisabledMods" or "OpenDisabledMods"){
                    if(choosingFolder || pickingUpdate || input.EnumerateObject().Count()!=1){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId,ok=false,error="Finish the current folder request and try again."}));
                        return;
                    }
                    choosingFolder=true;
                    bool disabledMods=op is "PickDisabledMods" or "OpenDisabledMods";
                    try{
                        if(op is "PickDownloads" or "PickDisabledMods"){
                            using var dialog=new FolderBrowserDialog{
                                Description=disabledMods?"Choose an empty folder on the game drive for disabled mods":"Choose an existing local downloads folder",
                                UseDescriptionForTitle=true,ShowNewFolderButton=false,AddToRecent=false};
                            var cancelled=dialog.ShowDialog(this)!=DialogResult.OK;
                            var path=cancelled?"":CheckDownloadsDirectory(dialog.SelectedPath);
                            response=JsonSerializer.Serialize(new{requestId,ok=true,result=new{cancelled,path}});
                        }else{
                            await gate.WaitAsync(token);
                            try{
                                var saved=await RunSettingsWorker(dataRoot,disabledMods?"{\"op\":\"ResolveDisabledMods\"}":"{\"op\":\"ResolveDownloads\"}",token);
                                if(token.IsCancellationRequested || page!=generation || updateClosing)return;
                                Process.Start(DownloadsExplorer(saved))?.Dispose();
                                response=JsonSerializer.Serialize(new{requestId,ok=true,result=new{opened=true}});
                            }finally{gate.Release();}
                        }
                    }catch(Exception ex){
                        DesktopTrace.Log("CONTEXT",area,$"{op} folder unavailable ({ex.GetType().Name}).");
                        response=JsonSerializer.Serialize(new{requestId,ok=false,error="Choose an existing local folder without links and save it before opening it."});
                    }finally{choosingFolder=false;}
                    if(!token.IsCancellationRequested && page==generation && !updateClosing)core.PostWebMessageAsJson(response);
                    return;
                }
                if(op=="StorageReview"){
                    area=DesktopTrace.Context("Storage review",requestId,default);
                    using var review=CancellationTokenSource.CreateLinkedTokenSource(token);
                    var job=Guid.NewGuid();
                    if(!updater.TryReserveStorageReview()){
                        const string wait="An ECC update is preparing to restart. Review storage again after the update finishes.";
                        DesktopTrace.Log("CONTEXT",area,wait);
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId,ok=false,error=wait}));
                        return;
                    }
                    jobs.Add(job,review);
                    try{
                        var report=await storageInventory.ReviewAsync(dataRoot,updater.Status,area,review.Token);
                        if(!token.IsCancellationRequested&&page==generation&&!updateClosing)
                            core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId,ok=true,result=report}));
                    }finally{jobs.Remove(job);updater.ReleaseStorageReview();}
                    return;
                }
                if(op is "InstallUpdate" or "RollbackUpdate"){
                    area=DesktopTrace.Context("ECC Updates · "+op,requestId,default);
                    if(pickingUpdate)throw new InvalidOperationException();
                    pickingUpdate=true;
                    string? reason;
                    try{reason=await RequestUpdateAsync(updater,input,op=="RollbackUpdate",token,area);}
                    finally{pickingUpdate=false;}
                    if(reason!=null){
                        DesktopTrace.Log("CONTEXT",area,"Update postponed. "+reason);
                        if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId,ok=false,error=reason,reported=true}));
                    }
                    return;
                }
                if(op=="VerifyOffline"){
                    area=DesktopTrace.Context("ECC Updates · VerifyOffline",requestId,default);
                    if(pickingUpdate || lan!=null || screenshot!=null || !updater.Status.ready){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=false,error="Wait for startup and any current picker, then turn off LAN access to choose a local file."}));
                        return;
                    }
                    pickingUpdate=true;
                    offlinePath=offlineVersion="";
                    try {
                        using var picker=new OpenFileDialog{Title="Verify offline ECC update",Filter="ECC Windows update|ECC-*-win-x64.zip",
                            AddToRecent=false,RestoreDirectory=true,DereferenceLinks=false,CheckFileExists=true};
                        DesktopTrace.Log("DEBUG",area,"Opening the local update picker. No installation requested.");
                        string version="",summary="Selection cancelled.";
                        if(picker.ShowDialog(this)==DialogResult.OK && lan==null){
                            var path=picker.FileName;
                            var channel=updater.Status.channel;
                            version=await Task.Run(()=>EccUpdateDownload.VerifyOffline(path,channel,token),token);
                            offlinePath=path;
                            offlineVersion=version;
                            summary="Signature, compatibility and inventory passed. Nothing installed.";
                        }
                        DesktopTrace.Log("CONTEXT",area,summary);
                        response=JsonSerializer.Serialize(new {requestId,ok=true,result=new {message=summary,version}});
                    }catch(Exception ex){
                        DesktopTrace.Log("ERROR",area,$"Offline package rejected ({ex.GetType().Name}). Check channel, signed manifest and archive. No files changed.");
                        response=JsonSerializer.Serialize(new {requestId,ok=false,error="Verification failed. Check the selected channel and keep the matching .json and .json.sig beside the original ZIP."});
                    }finally{pickingUpdate=false;}
                    if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(response);
                    return;
                }
                if(op is "CheckRelease" or "UpdateStatus" or "CancelUpdate" or "SaveUpdatePreferences" or "DownloadRelease" or "LaterRelease"){
                    area="ECC Updates";
                    health=op=="UpdateStatus";
                    if(op=="CheckRelease") _=updater.Check(requestId:requestId);
                    if(op=="DownloadRelease") _=updater.Download(requestId);
                    if(op=="LaterRelease") updater.Later();
                    if(op=="CancelUpdate") updater.Cancel();
                    if(op=="SaveUpdatePreferences")
                        await updater.SaveAsync(input.GetProperty("channel").GetString(),input.GetProperty("automatic").GetBoolean(),input.GetProperty("download").GetBoolean());
                    if(!token.IsCancellationRequested&&page==generation)
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=true,result=UpdateStatusView(updater)}));
                    return;
                }
                if(op is "Journal" or "Incident"){
                    area=DesktopTrace.Context("Desktop Journal",requestId,default);
                    DesktopTrace.Log("DEBUG",area,"Preparing the redacted Journal for this desktop.");
                    var result=await Task.Run(()=>{
                        var view=input.EnumerateObject().Count()==(op=="Incident"?4:1)
                            ? DesktopTrace.NotificationView("desktop",op=="Incident"?input:null,false)
                            : null;
                        if(view==null){
                            DesktopTrace.Log("CONTEXT",area,"Entry unavailable or changed since review. Refresh the Journal before trying again.");
                            return JsonSerializer.Serialize(new {requestId,ok=false,error="Incident unavailable or already updated. Refresh the Journal."});
                        }
                        if(op=="Incident")DesktopTrace.Log("CONTEXT",area,"Updated the selected notification. No server action was performed.");
                        return JsonSerializer.Serialize(new {requestId,ok=true,result=view});
                    },token);
                    if(!token.IsCancellationRequested&&page==generation){
                        core.PostWebMessageAsJson(result);
                        DesktopTrace.Log("CONTEXT",area,"Opened recent activity without exposing raw logs or server commands.");
                    }
                    return;
                }
                if(op=="Health"){
                    health=true;
                    var after=input.TryGetProperty("after",out var cursor)?cursor.GetInt64():0;
                    var badge=updater.Status.badge;
                    var feed=telemetry;
                    var snapshot=await Task.Run(()=>JsonSerializer.Serialize(new {requestId,ok=true,result=new {writer=DesktopTrace.Health(),events=DesktopTrace.Recent(after),recording=feed?.RecordingStatus,updateBadge=badge,journalUnread=DesktopTrace.UnreadCount("desktop")}}),token);
                    if(!token.IsCancellationRequested&&generation==page)core.PostWebMessageAsJson(snapshot);
                    return;
                }
                var id=input.TryGetProperty("job",out var j)?j.GetGuid():Guid.NewGuid();
                if(op=="CancelJob"){
                    if(jobs.TryGetValue(id,out var pending))pending.Cancel();
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=true,result=new {ok=pending!=null}}));
                    return;
                }
                if(op=="ArchiveSearch"){
                    area=DesktopTrace.Context("Log Explorer",requestId,default);
                    using var search=CancellationTokenSource.CreateLinkedTokenSource(token);
                    if(jobs.Count>=3||!jobs.TryAdd(id,search)){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=false,error="Wait for another search to finish."}));
                        return;
                    }
                    try{
                        DesktopTrace.Log("DEBUG",area,"Searching saved profile logs on a background worker.");
                        var query=input.GetRawText();
                        response=await Task.Run(async()=>{
                            var result=await RunSettingsWorker(dataRoot,query,search.Token,archive:true);
                            return JsonSerializer.Serialize(new {requestId,ok=true,result});
                        },search.Token);
                        DesktopTrace.Log("CONTEXT",area,"Returned filtered local log history. Live collection continued.");
                    }catch(Exception ex){
                        bool cancelled=search.IsCancellationRequested;
                        string error=cancelled?"Search cancelled.":ex is OperationCanceledException?"Search timed out. Narrow the search.":"Search failed. Check the saved profile, log location and permissions.";
                        DesktopTrace.Log(cancelled?"CONTEXT":"ERROR",area,error);
                        response=JsonSerializer.Serialize(new {requestId,ok=false,error});
                    }finally{jobs.Remove(id);}
                    if(!token.IsCancellationRequested&&generation==page)core.PostWebMessageAsJson(response);
                    return;
                }
                bool historyAction=op is "HistoryPreview" or "HistoryClassicPreview" or "HistoryArchive" or "HistoryDelete" or "HistoryArchiveCopy" or "HistoryCancel";
                if(historyAction||op is "Private" or "Replay" or "Sanitized" or "Preview" or "Cleanup" or "RetryRecording" or "JournalExport"){
                    area=DesktopTrace.Context("Diagnostics · "+op,requestId,default);
                    if(op=="JournalExport" && (diagnosticsBusy || servers?.Exiting==true || input.EnumerateObject().Count()!=1)){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=false,error="Close other diagnostics or shutdown reviews and retry the Journal export."}));
                        return;
                    }
                    if(diagnosticsBusy || servers?.Exiting==true || (op is not ("RetryRecording" or "JournalExport" or "HistoryCancel") && DesktopPreferences.Recording)){
                        core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=false,error="Stop recording, save settings and wait for active diagnostics to finish."}));
                        return;
                    }
                    var ticket=input.TryGetProperty("ticket",out var t)?t.GetString():null;
                    using var work=CancellationTokenSource.CreateLinkedTokenSource(token);
                    bool tracked=historyAction||op is "Private" or "Sanitized";
                    if(tracked&&!jobs.TryAdd(id,work))throw new InvalidDataException();
                    IProgress<object> updatesProgress=new Progress<object>(progress=>{
                        if(!work.IsCancellationRequested&&generation==page&&jobs.TryGetValue(id,out var current)&&ReferenceEquals(current,work))
                            core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,progress}));
                    });
                    diagnosticsBusy=true;
                    try{
                        DesktopTrace.Log("DEBUG",area,"Accepted the local diagnostics action.");
                        object result;
                        if(op=="RetryRecording"){
                            telemetry?.RetryRecording();
                            result=new {ok=true,message="Recording retry requested. Check the next sample."};
                        }else if(historyAction)
                            result=await history.RunWithProgressAsync(op,ticket,work.Token,
                                (stage,bytes,done,total)=>updatesProgress.Report(new {stage,bytes,done,total}));
                        else result=await Task.Run(()=>exports.RunAsync(op,ticket,work.Token,
                            (bytes,done,total)=>updatesProgress.Report(new {bytes,done,total}),requestId,DesktopTrace.MonitorError),token);
                        if(op is "Cleanup" or "HistoryArchive" or "HistoryDelete")telemetry?.RetryRecording();
                        var data=JsonSerializer.SerializeToElement(result);
                        bool success=data.GetProperty("ok").GetBoolean();
                        // DiagnosticExports already published its own correlated result.
                        if(historyAction)
                            DesktopTrace.Log(success||work.IsCancellationRequested?"CONTEXT":"ERROR",area,
                                data.GetProperty("message").GetString()!);
                        else if(op=="RetryRecording")DesktopTrace.Log("CONTEXT",area,"Recording retry requested.");
                        if(!token.IsCancellationRequested&&generation==page)
                            core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=true,result=data}));
                    }finally{if(tracked)jobs.Remove(id);diagnosticsBusy=false;}
                    return;
                }
                if(op=="Save"&&diagnosticsBusy){
                    core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,ok=false,error="Wait for diagnostics to finish before saving."}));
                    return;
                }
                if (op is not ("Get" or "Save")) throw new InvalidDataException();
                var payload = input.GetRawText();
                // Tie queue, validation, replacement and readback to a single operator action.
                // Never log the draft. Even an unsuccessful save can contain credentials.
                area=DesktopTrace.Context("Global Settings · "+op,requestId,default);
                DesktopTrace.Log("DEBUG", area, op == "Get" ? "Queued local settings load." : "Queued settings draft for validation.");
                DesktopTrace.Log("CONTEXT", area, op == "Get"
                    ? "Reading the saved settings so this page shows current values."
                    : "Waiting for exclusive access to compare the saved revision before replacing any settings.");
                if(op=="Save"){pendingWrites++;write=true;}
                await gate.WaitAsync(token);
                try
                {
                    DesktopTrace.Log("PERF",area,"Time in the settings queue before dispatch",timer.Elapsed.TotalMilliseconds);
                    if (page != generation || updateClosing) {
                        DesktopTrace.Log("CONTEXT",area,"The page closed or an update started while waiting. ECC cancelled before launching the settings worker.");
                        return;
                    }

                    var reply = await Task.Run(() => RunSettingsWorker(dataRoot, payload, token), token);
                    // The worker owns the terminal diagnosis. Returning it to the editor
                    // must not raise another incident when recording is enabled.
                    var diagnosis=DesktopTrace.Worker(reply,area,"SettingsBridge.ps1");
                    if (token.IsCancellationRequested || page != generation) return;
                    if (!reply.GetProperty("ok").GetBoolean())
                    {
                        var error = diagnosis ?? DesktopTrace.FailureMessage("settings.unknown");
                        response = JsonSerializer.Serialize(new { requestId, ok=false, error, reported=true });
                    }
                    else
                    {
                        var result = reply.GetProperty("result");
                        ApplyGlobalSettings(result.GetProperty("values"),area);
                        monitorPreferences=new(DesktopPreferences.DiscordPollSeconds,DesktopPreferences.MonitorAi,
                            DesktopPreferences.Verbose,DesktopPreferences.Recording);
                        var settings = result.EnumerateObject().ToDictionary(p => p.Name, p => p.Value);
                        settings["installedVersion"] = JsonSerializer.SerializeToElement(EccReleaseFeed.Current);
                        response = JsonSerializer.Serialize(new { requestId, ok=true, result=settings });
                        DesktopTrace.Log("CONTEXT", area, op == "Get" ? "Loaded local settings and defaults." :
                            "Confirmed the settings write by reading the saved file.");
                    }
                }
                finally { gate.Release(); }
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested) {
                    DesktopTrace.Log("CONTEXT",area,"ECC closed before receiving the settings result. Check the saved revision next time ECC opens.");
                    return;
                }
                if(area.StartsWith("Global Settings · Get ·",StringComparison.Ordinal) ||
                   area.StartsWith("Global Settings · Save ·",StringComparison.Ordinal)){
                    // No worker reply means a write may already have committed. Never retry it here.
                    var code=ex switch {
                        OperationCanceledException => "settings.timeout",
                        InvalidDataException => "settings.exit",
                        System.ComponentModel.Win32Exception => "settings.spawn",
                        IOException => "settings.io",
                        UnauthorizedAccessException => "settings.denied",
                        JsonException or KeyNotFoundException => "settings.response",
                        _ => "settings.unknown"
                    };
                    response=JsonSerializer.Serialize(new {requestId,ok=false,reported=true,error=DesktopTrace.TransportFailure(
                        area,code,timer.Elapsed.TotalMilliseconds,ex.Data["settingsExit"] as int?,ex as JsonException)});
                }else{
                    DesktopTrace.Log("ERROR", area, $"Local settings request interrupted ({ex.GetType().Name}). Check package files and Config permissions.");
                    response = JsonSerializer.Serialize(new { requestId, ok=false, error="Settings request interrupted. Reload to check the saved version before retrying." });
                }
            }
            finally { if(write)pendingWrites--; if(!health)DesktopTrace.Log("PERF", area, "Settings worker and queue duration", timer.Elapsed.TotalMilliseconds); }
            if (!token.IsCancellationRequested && page == generation) core.PostWebMessageAsJson(response);
        };
    }

    private async Task<JsonElement> RunSettingsWorker(string dataRoot, string input, CancellationToken token, bool profiles=false,bool archive=false)
    {
        var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"))
        {
            WorkingDirectory = dataRoot, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
            StandardInputEncoding = new UTF8Encoding(false), StandardOutputEncoding = Encoding.UTF8
        };
        info.Environment.Remove("PSModulePath");
        foreach (var arg in new[] { "-NoLogo","-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass",
            "-File", Path.Combine(dataRoot,"Desktop",archive?"ServerBridge.ps1":profiles?"ProfileBridge.ps1":"SettingsBridge.ps1"), "-Root", dataRoot })
            info.ArgumentList.Add(arg);
        if(archive)info.ArgumentList.Add("-ArchiveSearch");
        if(profiles){info.ArgumentList.Add("-Action");info.ArgumentList.Add("List");}
        using var process = Process.Start(info) ?? throw new InvalidOperationException();
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(token);
        timeout.CancelAfter(TimeSpan.FromSeconds(30));
        try
        {
            var output = process.StandardOutput.ReadToEndAsync(timeout.Token);
            var discard = process.StandardError.BaseStream.CopyToAsync(Stream.Null, timeout.Token);
            await process.StandardInput.WriteAsync(input.AsMemory(), timeout.Token);
            process.StandardInput.Close();
            await process.WaitForExitAsync(timeout.Token);
            await discard;
            if (process.ExitCode != 0) {
                var failure=new InvalidDataException();
                failure.Data["settingsExit"]=process.ExitCode;
                throw failure;
            }
            using var result = JsonDocument.Parse(await output);
            return result.RootElement.Clone();
        }
        finally { if (!process.HasExited) process.Kill(true); }
    }
}
