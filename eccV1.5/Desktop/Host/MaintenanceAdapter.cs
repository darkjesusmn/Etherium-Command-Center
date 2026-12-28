using System.Diagnostics;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed class MaintenanceRefusal(string reason):InvalidOperationException(reason);

internal sealed partial class ServerChannel
{
    private Action<string>? maintenanceFeed;

    // Never infer ownership from the browser's last rendering, a display name or a PID alone.
    internal static MaintenanceTarget MaintenanceIdentity(JsonElement row)
    {
        if(!row.GetProperty("online").GetBoolean() || row.TryGetProperty("shutdown",out _) ||
           !row.TryGetProperty("profileRevision",out var hash) ||
           hash.GetString() is not string revision || !Regex.IsMatch(revision,@"\A[A-F0-9]{64}\z") ||
           row.GetProperty("prefix").GetString() is not string prefix || !Regex.IsMatch(prefix,@"\A[A-Z0-9_-]{1,32}\z") ||
           !row.GetProperty("pid").TryGetInt32(out int pid) || pid<=0 ||
           !row.GetProperty("started").TryGetInt64(out long started) || started<=0)
            throw new MaintenanceRefusal("Check ownership, pending shutdown and launch revisions before scheduling maintenance.");
        return new(prefix,revision,pid,started);
    }

    internal async Task<MaintenanceTarget[]> MaintenanceTargets(CancellationToken token,string prefix="*")
    {
        var rows=await MaintenanceRequest(new {action="Status"},token);
        return rows.EnumerateArray().Where(row=>prefix=="*"||row.GetProperty("prefix").GetString()==prefix)
            .Select(MaintenanceIdentity).ToArray();
    }

    private async Task<JsonElement> MaintenanceRequest(object request,CancellationToken token,Action<JsonElement>? backup=null,
        Action<JsonElement>? observe=null,Action? beforeDispatch=null)
    {
        pending++;
        try{
            await gate.WaitAsync(token);
            try{
                if(LostWorker||Exiting||PausedForRecovery||updating.Count!=0||manualTargets.Count!=0)
                    throw new MaintenanceRefusal("Resolve active server operations or recovery before maintenance.");
                beforeDispatch?.Invoke();
                var packet=await Task.Run(async ()=>{
                    using var doc=await Exchange(JsonSerializer.Serialize(request));
                    var reply=doc.RootElement;
                    observe?.Invoke(reply);
                    var servers=reply.TryGetProperty("servers",out var rows)?rows.Clone():default;
                    var feed=servers.ValueKind==JsonValueKind.Array?JsonSerializer.Serialize(new{
                        type="monitor.result",servers,logs=reply.GetProperty("logs"),recoveries=reply.GetProperty("recoveries")
                    }):null;
                    return (servers,feed,archive:reply.TryGetProperty("maintenanceBackup",out var archive)?archive.Clone():default,
                        events:reply.TryGetProperty("discordEvents",out var events)?events.Clone():default,
                        ok:reply.GetProperty("ok").GetBoolean(),error:reply.TryGetProperty("error",out var error)?error.GetString():null);
                },token);
                if(packet.feed==null){active=true;throw new MaintenanceRefusal("Worker ownership is uncertain. Inspect the game console.");}
                running.Clear();
                foreach(var row in packet.servers.EnumerateArray())running.Add(row.GetProperty("prefix").GetString()!);
                active=running.Count!=0;
                discord?.RouteEvents(packet.events);
                try{maintenanceFeed?.Invoke(packet.feed);}
                catch(Exception){DesktopTrace.Log("DEBUG","Maintenance","View changed while publishing worker status.");}
                if(!packet.ok)throw new MaintenanceRefusal(packet.error switch{
                    "Maintenance requires a configured graceful stop. Process termination is unsupported." =>
                        "Configure graceful stdin or API shutdown before scheduling maintenance.",
                    "Game process not verified. Check the launcher before sending another command." =>
                        "ECC could not verify the game process. Check the launcher and saved process name before rescheduling.",
                    "Maintenance requires the original owned console input stream." =>
                        "Verify the original game console input stream before scheduling maintenance.",
                    "No new game backup ZIP was found since shutdown began." or "The new backup archive has no data files." =>
                        "No new backup ZIP with data was confirmed. Inspect the game backup folder.",
                    "Backup checks require a configured local Hytale backup directory." or "The configured backup folder is missing." =>
                        "Backup checks need an existing local Hytale backup folder.",
                    "Automatic game updates are only supported for Hytale." => "Select Hytale for automatic game updates.",
                    "No supported startup readiness check for this game." => "This game has no supported joinability check.",
                    "Enable a supported player notice command or turn off player notices before scheduling." =>
                        "Player notices are unavailable for this server.",
                    "The maintenance save request failed. No stop command was sent. Check the game console." =>
                        "The save request failed. No stop command was sent. Check the game console.",
                    _=>"Maintenance refused. Check the saved profile, process ownership and game console before recovery."
                });
                backup?.Invoke(packet.archive);
                return packet.servers;
            }finally{gate.Release();}
        }finally{pending--;}
    }

    // Reading a stored ZIP entry to EOF can succeed even with damaged contents.
    // Compare every expanded entry against the archive's CRC-32 without extracting it.
    private static class BackupChecksum
    {
        private static readonly uint[] table=Build();
        private static uint[] Build()
        {
            var values=new uint[256];
            for(uint i=0;i<values.Length;i++){
                uint value=i;
                for(int bit=0;bit<8;bit++)value=(value>>1)^((value&1)==0?0u:0xEDB88320u);
                values[i]=value;
            }
            return values;
        }
        internal static uint Append(uint crc,ReadOnlySpan<byte> data)
        {
            foreach(byte value in data)crc=table[(crc^value)&255]^(crc>>8);
            return crc;
        }
    }

    // The native worker supplies the candidate directly. No path enters the view, plan or journal.
    internal static void VerifyMaintenanceBackup(JsonElement candidate,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if(candidate.ValueKind!=JsonValueKind.Object||candidate.GetProperty("path").GetString() is not string path||
           !path.EndsWith(".zip",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException();
        DiagnosticExports.Check(path);
        using var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        var identity=DiagnosticExports.Verify(file.SafeFileHandle,path);
        if(identity.Bytes!=candidate.GetProperty("size").GetInt64()||identity.Written!=candidate.GetProperty("written").GetInt64())
            throw new InvalidDataException();
        using var zip=new ZipArchive(file,ZipArchiveMode.Read,true);
        if(zip.Entries.Count is 0 or >250000)throw new InvalidDataException();
        var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var invalidChars=Path.GetInvalidFileNameChars();
        long remaining=128L<<30;
        bool data=false;
        var buffer=new byte[65536];
        foreach(var entry in zip.Entries){
            token.ThrowIfCancellationRequested();
            string name=entry.FullName.Replace('\\','/');
            bool directory=name.EndsWith('/');
            if(directory)name=name[..^1];
            if(name.Length>4096||!names.Add(name)||name.Split('/').Any(part=>part.Length==0||part.EndsWith('.')||
               part.EndsWith(' ')||part.IndexOfAny(invalidChars)>=0)||
               (entry.ExternalAttributes&0x400)!=0||((entry.ExternalAttributes>>28)&15) is not (0 or 4 or 8)||
               entry.IsEncrypted||entry.Length>remaining||directory&&entry.Length!=0)throw new InvalidDataException();
            using var input=entry.Open();
            long actual=0;
            uint crc=uint.MaxValue;
            int count;
            while((count=input.Read(buffer))>0){
                token.ThrowIfCancellationRequested();
                if((actual+=count)>entry.Length)throw new InvalidDataException();
                crc=BackupChecksum.Append(crc,buffer.AsSpan(0,count));
            }
            if(actual!=entry.Length||~crc!=entry.Crc32)throw new InvalidDataException();
            remaining-=actual;
            data|=actual!=0;
        }
        if(!data||DiagnosticExports.Verify(file.SafeFileHandle,path)!=identity)throw new InvalidDataException();
    }

    internal static MaintenanceTarget ConfirmMaintenanceTarget(JsonElement rows,MaintenanceStep step,bool launched=false)
    {
        var matches=rows.EnumerateArray().Where(r=>r.GetProperty("prefix").GetString()==step.Prefix).ToArray();
        if(matches.Length!=1)throw new MaintenanceRefusal("Expected one managed server for this profile.");
        var target=MaintenanceIdentity(matches[0]);
        if(target.Revision!=step.Revision||!launched&&(target.Pid!=step.Pid||target.Started!=step.Started))
            throw new MaintenanceRefusal("Server identity changed during maintenance.");
        return target;
    }

    internal async Task<MaintenanceResult> MaintenanceAction(MaintenanceStep step,CancellationToken token)
    {
        string area=$"Maintenance · {step.Kind} [{step.Prefix}]";
        long start=Stopwatch.GetTimestamp();
        try{
            token.ThrowIfCancellationRequested();
            var prefix=step.Prefix;
            var profileRevision=step.Revision;
            bool noSaveCommand=false;
            string message=$"Scheduled maintenance in {step.Minutes} minute(s). Please log out safely.";
            DesktopTrace.Log("DEBUG",area,"Checking the pinned launch and saved profile.");
            Task<JsonElement> Check(string action,Action<JsonElement>? backup=null)=>MaintenanceRequest(new {
                action,prefix,profileRevision,maintenance=true,kind=step.Kind,pid=step.Pid,started=step.Started,
                backup=step.Backup,update=step.Update,players=step.Players,mode="chat",text=message
            },token,backup,reply=>{
                if(step.Kind=="Preflight"&&reply.TryGetProperty("noSaveCommand",out var skipped))
                    noSaveCommand=skipped.GetBoolean();
            });
            switch(step.Kind){
                case "Preflight":
                case "Announce":
                case "Save":
                    ConfirmMaintenanceTarget(await Check("Maintenance"),step);
                    if(step.Kind=="Preflight"&&step.Update)await MaintenanceHytale(step,false,area,token);
                    if(step.Discord && step.Kind is "Preflight" or "Announce"){
                        if(discord==null)return new(false,"Connect the Discord bot before maintenance.");
                        await discord.MaintenanceEmbed(step,message,token);
                    }
                    // Stop-GameServer owns the single save, wait and graceful exit. Never send a second save here.
                    if(step.Kind=="Save"){
                        DesktopTrace.Log("CONTEXT",area,"Ownership checked. Configured save commands run during shutdown.");
                        return new(true,"Save and stop ownership checked.");
                    }
                    break;
                case "Notice":
                    ConfirmMaintenanceTarget(await Check("Maintenance"),step);
                    ConfirmMaintenanceTarget(await Check("Send"),step);
                    break;
                case "Stop":
                    await Check("Stop");
                    if(InUse(prefix))return new(false,"Exit remains unconfirmed. Check the game, launcher and crash recovery.");
                    break;
                case "Backup":
                    JsonElement archive=default;
                    await Check("Maintenance",value=>archive=value);
                    if(InUse(prefix))return new(false,"A server or recovery is still active.");
                    try{await Task.Run(()=>VerifyMaintenanceBackup(archive,token),token);}
                    catch(Exception ex) when(ex is IOException or InvalidDataException or UnauthorizedAccessException){
                        throw new MaintenanceRefusal("Backup verification failed. Check the new archive before proceeding.");
                    }
                    DesktopTrace.Log("CONTEXT",area,"Verified fresh backup ZIP entry lengths and checksums. Game restore remains unconfirmed.");
                    return new(true,"Backup archive verified. Game restore remains unconfirmed.");
                case "Update":
                    await Check("Preflight");
                    await MaintenanceHytale(step,true,area,token);
                    break;
                case "Verify":
                    await Check("Preflight");
                    break;
                case "Start":
                    if(InUse(prefix))return new(false,"A server or recovery is still active.");
                    var launch=ConfirmMaintenanceTarget(await Check("Start"),step,true);
                    return new(true,"New launch confirmed. Waiting for gameplay readiness.",launch.Pid,launch.Started);
                case "Joinable":
                case "Complete":
                    while(true){
                        var rows=await Check("Status");
                        ConfirmMaintenanceTarget(rows,step);
                        var row=rows.EnumerateArray().Single(r=>r.GetProperty("prefix").GetString()==prefix);
                        if(row.GetProperty("gamePids").GetArrayLength()>0&&row.GetProperty("joinable").GetBoolean()&&
                           (!row.TryGetProperty("login",out var login)||login.GetProperty("joinable").GetBoolean()))break;
                        if(step.Kind=="Complete"||row.GetProperty("readyExpired").GetBoolean()||Stopwatch.GetElapsedTime(start)>TimeSpan.FromMinutes(30))
                            return new(false,"No confirmed joinable signal for this launch. Check startup logs and authentication.");
                        await Task.Delay(2000,token);
                    }
                    if(step.Kind=="Complete"){
                        if(discord==null)return new(false,"Discord is unavailable. Completion was not announced.");
                        await discord.MaintenanceEmbed(step,"Maintenance complete. The server is ready to join.",token);
                    }
                    break;
                default:return new(false,"Unsupported maintenance action.");
            }
            DesktopTrace.Log("CONTEXT",area,noSaveCommand?"No separate save command is configured. The game controls saving.":"The requested maintenance step was confirmed.");
            return new(true,$"{step.Kind} confirmed for {prefix}.",NoSaveCommand:noSaveCommand);
        }catch(MaintenanceRefusal ex){
            DesktopTrace.Log("ERROR",area,ex.Message);
            return new(false,ex.Message);
        }finally{DesktopTrace.Log("PERF",area,"Maintenance adapter",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
    }

    // Device prompts are interactive. Signal cancellation on the reader thread before it can
    // outlive the job handle. This path never forwards approval codes to a view or receipt.
    private sealed class MaintenanceProgress(EventWaitHandle cancel):IProgress<string>
    {
        public void Report(string json){if(json.Contains("\"url\"",StringComparison.Ordinal))cancel.Set();}
    }

    private async Task<string?> MaintenanceHytale(MaintenanceStep step,bool install,string area,CancellationToken token,string? downloaderReview=null)
    {
        if(install&&InUse(step.Prefix)||!updating.Add(step.Prefix))throw new MaintenanceRefusal("The game files are busy.");
        try{
            var job=Guid.NewGuid().ToString();
            using var cancel=new EventWaitHandle(false,EventResetMode.ManualReset,@"Local\ECC-Hytale-"+job);
            using var registration=token.Register(()=>cancel.Set());
            var input=JsonSerializer.Serialize(new{operation="Hytale",op=install?"ServerUpdate":"Files",
                prefix=step.Prefix,profileRevision=step.Revision,maintenance=true,job,downloaderReview});
            var progress=new MaintenanceProgress(cancel);
            await toolSlots.WaitAsync(token);
            try{
                return await Task.Run(async ()=>{
                    using var reply=JsonDocument.Parse(await RunTool(false,false,"Hytale",input,0,area,progress));
                    var packet=reply.RootElement;
                    if(!packet.GetProperty("ok").GetBoolean()&&downloaderReview!=null&&packet.TryGetProperty("error",out var error)&&
                       error.GetString()==ChangedDownloader)throw new InvalidDataException(ChangedDownloader);
                    if(!packet.GetProperty("ok").GetBoolean())throw new MaintenanceRefusal(
                        downloaderReview!=null?"Hytale could not verify or run the reviewed downloader. Check the installation and request a fresh review.":
                        "Hytale game tools refused the action. Check the downloader and installed files.");
                    var result=packet.GetProperty("result");
                    var files=result.GetProperty("hytale");
                    if(result.GetProperty("profileRevision").GetString()!=step.Revision||
                       !files.GetProperty("downloader").GetBoolean()||!files.GetProperty("login").GetBoolean()||
                       install&&(!result.TryGetProperty("serverUpdated",out var done)||!done.GetBoolean()||
                           !result.TryGetProperty("installVerified",out var verified)||!verified.GetBoolean()||
                           !files.GetProperty("server").GetBoolean()||!files.GetProperty("assets").GetBoolean()))
                        throw new MaintenanceRefusal("Check the Hytale downloader login, server and assets before continuing.");
                    return result.TryGetProperty("downloaderHash",out var hash)?hash.GetString():null;
                },token);
            }finally{toolSlots.Release();}
        }finally{updating.Remove(step.Prefix);}
    }
}

internal sealed partial class DiscordChannel
{
    internal async Task MaintenanceEmbed(MaintenanceStep step,string message,CancellationToken token)
    {
        await gate.WaitAsync(token);
        try{
            var routes=Routes(account.settings).Where(r=>r.notices&&Applies(r,step.Prefix)).ToArray();
            if(disposed||draining||disconnectRequested||!connected||routes.Length==0||
               !account.revisions.TryGetValue(step.Prefix,out var approved)||approved!=step.Revision)
                throw new MaintenanceRefusal("Connect Discord and approve a bot notice channel for the saved profile revision.");
            if(step.Kind=="Preflight")return;
            var card=new Embed($"{step.Prefix} · Maintenance",message,step.Kind=="Complete"?"#2ECC71":"#F1C40F");
            foreach(var route in routes){
                token.ThrowIfCancellationRequested();
                if(disposed||draining||disconnectRequested||!connected)throw new MaintenanceRefusal("Discord disconnected during maintenance.");
                try{await Send(route.id,"",card);}
                catch(Notice){throw new MaintenanceRefusal("Discord rejected a maintenance embed. Review channel permissions and delivery.");}
                catch(Exception){connected=false;CloseWorker();throw new MaintenanceRefusal("Discord delivery is uncertain. Check channels before retrying.");}
            }
            if(post!=null)await PushChanges(page);
        }finally{gate.Release();}
    }
}
