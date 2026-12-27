using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Threading.Channels;

namespace Ecc.Desktop;

// Event producers never open a log or wait for storage. Do not pass request bodies,
// command text, config values, raw exceptions, paths or console output here.
internal sealed class DesktopTrace : IDisposable
{
    // Keep accepted rows in request order. Normal traffic cannot consume the
    // last 16,384 slots, even while a batch is awaiting a disk retry.
    private const int RegularLimit=32768, Capacity=RegularLimit+16384;
    private readonly record struct Entry(string Text,bool Critical);
    private sealed record Notice(long id,long time,string level,string area,string detail,double? ms);
    private readonly Queue<Notice> notices=new(),recording=new(),journal=new();
    private long skipped;
    private void Remember(string level,string area,string detail,double? ms=null,bool alert=false){
        lock(notices){
            bool capture=DesktopPreferences.Recording;
            bool visible=alert||capture;
            var row=new Notice(visible?++noticeId:0,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),level,area,detail,
                ms is double value && double.IsFinite(value)?Math.Round(value,1):null);
            if(journal.Count>=384)journal.Dequeue();
            journal.Enqueue(row);
            if(visible){
                if(notices.Count>=256)notices.Dequeue();
                notices.Enqueue(row);
            }
            if(capture){
                if(recording.Count>=256){recording.Dequeue();Interlocked.Increment(ref skipped);}
                recording.Enqueue(row);
            }
        }
    }
    internal static object[] TakeRecordingEvents(){
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        lock(trace.notices){
            if(trace.recording.Count==0)return [];
            var rows=trace.recording.ToArray();
            trace.recording.Clear();
            return rows;
        }
    }
    internal static object[] Journal(){
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        lock(trace.notices)return trace.journal.ToArray();
    }
    // Session only. Index fixed alert explanations before popup suppression.
    // Never retain the original error, request body or worker output here.
    private sealed record Change(string action,long time);
    private sealed record Incident(long id,string level,string area,string profile,string detail,long firstTime,long time,
        long count,long acknowledgedAt,long resolvedAt,Change[] history){
        internal int? Request {get;init;}
        public bool acknowledged=>acknowledgedAt!=0;
        public bool resolved=>resolvedAt!=0;
        public Incident Transition(string action,long now)=>this with {
            acknowledgedAt=action=="acknowledge"?now:action=="reopen"?0:acknowledgedAt,
            resolvedAt=action is "resolve" or "cleared"?now:action=="reopen"?0:resolvedAt,
            history=[..history.TakeLast(7),new Change(action,now)]
        };
    }
    private long incidentId;
    private readonly Dictionary<(string Level,string Area,string Reason),Incident> incidents=new();
    private static int? StripRequest(ref string area){
        int request=area.LastIndexOf(" · request ",StringComparison.Ordinal);
        if(request<0)return null;
        bool valid=int.TryParse(area.AsSpan(request+11),out int id);
        area=area[..request];
        return valid?id:null;
    }
    private void ObserveIncident(string level,string area,string reason){
        var request=StripRequest(ref area);
        if(!area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c)))area="Desktop";
        var key=(level,area,reason);
        lock(notices){
            long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            if(incidents.TryGetValue(key,out var current)){
                if(current.resolved&&level!="CONTEXT")current=current.Transition("reopen",now);
                incidents[key]=current with {count=current.count+1,time=now,resolvedAt=level=="CONTEXT"?now:0,Request=request};
                return;
            }
            if(incidents.Count>=128){
                // Retain open issues ahead of old resolutions and routine successes.
                var oldest=incidents.MinBy(pair=>(pair.Value.resolved?0:1,pair.Value.time,pair.Value.id));
                if(level=="CONTEXT"&&!oldest.Value.resolved)return;
                incidents.Remove(oldest.Key);
                if(oldest.Value.area.StartsWith("Server Control · Login for [",StringComparison.Ordinal)&&
                   loginWarnings.TryGetValue(oldest.Value.profile,out var active)&&active.Message==oldest.Value.detail)
                    loginWarnings.Remove(oldest.Value.profile);
            }
            int start=area.LastIndexOf('[');
            string profile=start>=0&&area.EndsWith(']')?area[(start+1)..^1]:"";
            if(profile.Length>32||!profile.All(c=>char.IsAsciiLetterOrDigit(c)||c is '_' or '-'))profile="";
            incidents[key]=new(++incidentId,level,area,profile,reason,now,now,1,0,level=="CONTEXT"?now:0,[]){Request=request};
        }
    }
    internal static void LaunchPressure(string prefix,string headline){
        if(prefix.Length is <1 or >32||!prefix.All(c=>char.IsAsciiLetterOrDigit(c)||c is '-' or '_'))return;
        var reason=headline switch {
            "Projected memory exceeds host capacity" or "Limited CPU and memory after launch" or
            "Limited memory after launch" or "High CPU demand after launch"=>headline,
            _=>"Resource pressure likely after launch"
        };
        Volatile.Read(ref current)?.ObserveIncident("WARN","Resource planning · ["+prefix+"]",
            reason+". Review Performance or start fewer servers. Launch remains available.");
    }
    internal static object[] Incidents(){
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        Incident[] rows;
        lock(trace.notices)rows=trace.incidents.Values.ToArray();
        return rows.OrderByDescending(i=>i.time).ThenByDescending(i=>i.id).ToArray();
    }
    internal static object? JournalView(JsonElement? update=null){
        if(update is {} input&&(input.ValueKind!=JsonValueKind.Object||
            !input.TryGetProperty("id",out var key)||key.ValueKind!=JsonValueKind.Number||!key.TryGetInt64(out var id)||
            !input.TryGetProperty("action",out var action)||action.ValueKind!=JsonValueKind.String||
            !ChangeIncident(id,action.GetString())))return null;
        return new {writer=Health(),events=Journal(),incidents=Incidents()};
    }
    internal static bool ChangeIncident(long id,string? action){
        var trace=Volatile.Read(ref current);
        if(trace==null||id<=0||action is not ("acknowledge" or "resolve" or "reopen"))return false;
        lock(trace.notices){
            var pair=trace.incidents.FirstOrDefault(p=>p.Value.id==id);
            if(pair.Value==null||pair.Value.level=="CONTEXT"||pair.Value.resolved!=(action=="reopen")||
               action=="acknowledge"&&pair.Value.acknowledged)return false;
            trace.incidents[pair.Key]=pair.Value.Transition(action,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
            return true;
        }
    }
    private readonly Dictionary<(string Level,string Area,string Message),long> recentAlerts=new();
    private readonly Channel<Entry> events=Channel.CreateBounded<Entry>(
        new BoundedChannelOptions(Capacity){SingleReader=true,AllowSynchronousContinuations=false});
    private static DesktopTrace? current;
    private long errors,warnings,context,performance,debug;
    private sealed record ProfileDisk(string Prefix,long Started,long Time,string Quality,double? Read,double? Write);
    private volatile ProfileDisk[] profiles=[];
    // The worker sends the same login state on every poll. Retain only its
    // numeric identity and a fixed explanation, never the device link or code.
    private readonly Dictionary<string,(long Started,long Expires,string Message)> loginWarnings=new();
    private void ObserveLogin(JsonElement row){
        if(row.ValueKind!=JsonValueKind.Object||!row.TryGetProperty("login",out var login)||login.ValueKind!=JsonValueKind.Object||
           !login.TryGetProperty("state",out var state)||state.ValueKind!=JsonValueKind.String||
           !row.TryGetProperty("prefix",out var prefix)||prefix.ValueKind!=JsonValueKind.String||
           prefix.GetString() is not {Length:>0 and <=32} key||!key.All(c=>char.IsAsciiLetterOrDigit(c)||c is '_' or '-'))return;
        static long Number(JsonElement source,string name)=>source.ValueKind==JsonValueKind.Object&&
            source.TryGetProperty(name,out var n)&&n.ValueKind==JsonValueKind.Number&&n.TryGetInt64(out var value)?value:0;
        row.TryGetProperty("device",out var device);
        var message=login.TryGetProperty("joinable",out var ready)&&ready.ValueKind==JsonValueKind.True?"":state.GetString() switch {
            "Pending"=>"Hytale server approval pending. Open Server Login and approve the device before the code expires.",
            "Expired"=>"Hytale server login expired. Open Server Login and request a new code.",
            "Failed"=>"Hytale server login failed. Check the server console and retry Server Login.",
            "Cancelled" or "Succeeded" or "Stopped"=>"",
            _=>null
        };
        if(message==null)return;
        lock(notices){
            var next=(Started:Number(row,"started"),Expires:Number(device,"expires"),Message:message);
            if(loginWarnings.TryGetValue(key,out var prior)){
                if(prior==next)return;
                // The server can report a deadline after the original prompt.
                if(prior.Started==next.Started&&prior.Message==message&&(prior.Expires==0||next.Expires==0)){
                    if(next.Expires!=0)loginWarnings[key]=next;
                    return;
                }
                loginWarnings.Remove(key);
                ClearWarning($"Server Control · Login for [{key}]",prior.Message);
            }
            if(message.Length==0)return;
            ObserveIncident("WARN",$"Server Control · Login for [{key}]",message);
            loginWarnings[key]=next;
        }
    }
    private void ClearWarning(string area,string message){
        var request=StripRequest(ref area);
        lock(notices){
            var key=("WARN",area,message);
            if(incidents.TryGetValue(key,out var prior)&&!prior.resolved&&prior.Request==request)
                incidents[key]=prior.Transition("cleared",DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
        }
    }
    internal static void ObserveProfiles(JsonElement rows)
    {
        var trace=Volatile.Read(ref current);
        if(trace==null)return;
        foreach(var row in rows.EnumerateArray())trace.ObserveLogin(row);
        if(!DesktopPreferences.Recording){trace.profiles=[];return;}
        static long Stamp(JsonElement item,string name)=>item.TryGetProperty(name,out var v)&&
            v.ValueKind==JsonValueKind.Number&&v.TryGetInt64(out var n)&&n>0?n:0;
        static double? Rate(JsonElement item,string name)=>item.TryGetProperty(name,out var v)&&
            v.ValueKind==JsonValueKind.Number&&v.TryGetDouble(out var n)&&double.IsFinite(n)&&n>=0?n:null;
        var list=new List<ProfileDisk>();
        foreach(var row in rows.EnumerateArray()){
            if(row.ValueKind!=JsonValueKind.Object||!row.TryGetProperty("online",out var online)||online.ValueKind!=JsonValueKind.True||
               !row.TryGetProperty("prefix",out var id)||id.ValueKind!=JsonValueKind.String||
               id.GetString() is not {Length:>0 and <=12} key||!key.All(c=>char.IsAsciiLetterUpper(c)||char.IsAsciiDigit(c)))continue;
            var started=Stamp(row,"started");
            if(!row.TryGetProperty("tree",out var tree)||tree.ValueKind!=JsonValueKind.Object||started==0){
                list.Add(new(key,started,0,"Unavailable",null,null));
            }else{
                var quality=tree.TryGetProperty("quality",out var q)&&q.ValueKind==JsonValueKind.String?q.GetString():null;
                if(quality is not ("Valid" or "Baseline" or "Stopped" or "Stale" or "Ambiguous"))quality="Unavailable";
                list.Add(new(key,started,Stamp(tree,"time"),quality,Rate(tree,"read"),Rate(tree,"write")));
            }
            if(list.Count==65)break;
        }
        trace.profiles=list.ToArray();
    }
    internal static void RecordingContext(Dictionary<string,object> row)
    {
        var t=Volatile.Read(ref current);
        if(t==null)return;
        row["journal.events"]=TakeRecordingEvents();
        row["journal.skipped"]=Interlocked.Read(ref t.skipped);
        row["journal.errors"]=Interlocked.Read(ref t.errors);
        row["journal.warnings"]=Interlocked.Read(ref t.warnings);
        row["journal.context"]=Interlocked.Read(ref t.context);
        row["journal.performance"]=Interlocked.Read(ref t.performance);
        row["journal.debug"]=Interlocked.Read(ref t.debug);
        row["journal.dropped"]=Interlocked.Read(ref t.dropped);
        var snapshots=t.profiles;
        if(snapshots.Length>64)row["profiles.truncated"]=1;
        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        foreach(var disk in snapshots.Take(64)){
            var prefix="profile."+disk.Prefix+".";
            row[prefix+"started"]=disk.Started;
            long age=now-disk.Time;
            if(disk.Time==0||disk.Time<disk.Started||age is <0 or >5000){
                row[prefix+(disk.Time==0?"Unavailable":"Stale")]=1;
                continue;
            }
            row[prefix+"time"]=disk.Time;
            row[prefix+disk.Quality]=1;
            if(disk.Quality=="Valid"&&disk.Read.HasValue)row[prefix+"read"]=disk.Read.Value;
            // PerformanceBridge emits each direction only when that reading is valid.
            if(disk.Write.HasValue)row[prefix+"write"]=disk.Write.Value;
        }
    }
    private long dropped,droppedErrors,failures,noticeId;
    private int regular,pending,closing;
    private volatile string state="Starting";
    internal static volatile bool DebugEnabled=true;
    private readonly Task writer;
    private readonly SemaphoreSlim closingSignal=new(0,1);
    private static long pollCount,lines,slowest,lastReport=Environment.TickCount64;
    public DesktopTrace(string root,bool smoke)
    {
        Volatile.Write(ref current,this);
        writer=Task.Run(()=>WriteLoop(Path.Combine(root,"Logs","Desktop")));
        Log("CONTEXT","Startup",smoke?"Started isolated desktop checks.":"Opening the desktop workspace.");
    }

    internal static object Health()
    {
        var trace=Volatile.Read(ref current);
        string state=trace?.state??"Stopped";
        return new {state,
            skipped=trace==null?0:Interlocked.Read(ref trace.skipped),
            dropped=trace==null?0:Interlocked.Read(ref trace.dropped),
            droppedErrors=trace==null?0:Interlocked.Read(ref trace.droppedErrors),
            failures=trace==null?0:Interlocked.Read(ref trace.failures),
            pending=trace==null?0:Volatile.Read(ref trace.pending),
            message=state switch {
                "Healthy"=>"Desktop journal is writable.",
                "Retrying"=>"Desktop journal is unavailable. Retrying in the background. Check free space and permissions.",
                "Starting"=>"Opening the desktop journal.",
                _=>"Desktop journal is stopped."
            }};
    }

    internal static object[] Recent(long after)
    {
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        lock(trace.notices)return trace.notices.Where(n=>n.id>after).Cast<object>().ToArray();
    }

    private void Notify(string level,string detail,string area="Diagnostics",bool coalesce=false)
    {
        lock(notices){
            ObserveIncident(level,area,area=="Diagnostics"&&detail.StartsWith("Queue full.",StringComparison.Ordinal)
                ?"Journal capacity was reached. Review dropped entries and check available disk space.":detail);
            if(coalesce && !DesktopPreferences.Recording){
                // Collapse polling retries only in Program. The journal and counters retain every event.
                var key=(level,area,detail);
                long now=Environment.TickCount64;
                if(recentAlerts.TryGetValue(key,out var previous)&&now-previous<120000)return;
                if(recentAlerts.Count>=128)recentAlerts.Remove(recentAlerts.MinBy(p=>p.Value).Key);
                recentAlerts[key]=now;
            }
            Remember(level,area,detail,alert:true);
        }
    }

    internal static string JoinFailure(string? detail)=>detail switch {
        "Join lookup failed. Cannot read http.json. Check permissions and file locks." or
        "Join lookup failed. Invalid http.json. Check JSON syntax and the game port." or
        "Join lookup failed. Local connections only. Review the bind address in http.json before LAN use." or
        "Join lookup failed. Missing http.json. Check the server folder and config path." or
        "Join lookup failed. Profile changed or disappeared. Reload profiles before retrying." or
        "Join lookup timed out. The profile reader is busy. Retry the read." or
        "Join lookup timed out. Retry the read."=>detail,
        _=>"Join lookup failed. Check the desktop package and profile permissions."
    };
    private void Alert(string level,string area,string detail)
    {
        // Opening the dialog reports a UI event, not a second underlying failure.
        if(area=="Patch dialogs"&&detail=="Opened a Patch error prompt.")return;
        if(area=="ServerBridge.ps1"&&detail.StartsWith("ServerBridge.ps1 · Execute raised ",StringComparison.Ordinal))return;
        // PlayerPolicy emits the profile-specific reason. Keep per-probe errors in the journal only.
        if(area=="ServerBridge.ps1"&&detail.StartsWith("CommandBridge.ps1 · Get-DesktopPlayers raised ",StringComparison.Ordinal))return;
        // Use fixed descriptions. Never copy raw worker errors, paths, commands or request data.
        if(area.StartsWith("Desktop bridge · server.",StringComparison.Ordinal)&&
           detail.EndsWith("The worker rejected this request. Review the related journal entry.",StringComparison.Ordinal))
            return; // The host reports the cause and the server UI already displays the rejection.
        if(area=="ServerBridge.ps1"&&detail.StartsWith("DiskTraceSession.cs · Sampler.DiskTraceSession raised ",StringComparison.Ordinal))
            return; // The corresponding Performance sample carries the disk failure category.
        var request=area.LastIndexOf(" · request ",StringComparison.Ordinal);
        var suffix=request>=0 && (DesktopPreferences.Recording||area.StartsWith("Profiles · Join",StringComparison.Ordinal)) && long.TryParse(area.AsSpan(request+11),out var id)?$" · request {id}":"";
        if(request>=0)area=area[..request];
        var safeArea=area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c))?area:"Desktop";
        var message=safeArea switch {
            "LAN console" when detail.StartsWith("Browser device ",StringComparison.Ordinal)&&detail.Contains("errors. Check the affected browser tab",StringComparison.Ordinal)=>
                "A browser reported an interface error. Check its current view before retrying. This does not confirm a failed server operation.",
            "Navigation" when detail=="Navigation animation unavailable. The selected page remains open."=>detail,
            "Appearance" when detail=="Unable to apply the palette preview."=>detail,
            "Performance" when detail=="Performance chart refresh failed"=>"A chart could not refresh. Check the last sample and reopen Performance.",
            _ when detail.StartsWith("Shutdown still pending after ",StringComparison.Ordinal)=>
                "Shutdown is still pending. Check the game log for saves or backups. ECC did not force a stop. Wait for exit before restarting.",
            _ when detail.StartsWith("Stop delivery was not confirmed.",StringComparison.Ordinal)=>
                "Stop delivery was not confirmed. Check the server log and process before retrying. ECC did not force a stop.",
            _ when detail.StartsWith("Server identity changed.",StringComparison.Ordinal)=>
                "Server identity changed. ECC refused to terminate the remaining processes. Check the server process before retrying.",
            "Startup" when detail.StartsWith("Previous desktop did not confirm",StringComparison.Ordinal)=>
                "Previous ECC session ended unexpectedly. Check for running servers and overdue tasks before resuming actions in Recovery.",
            "Performance" when detail.StartsWith("Disk capture Unavailable: Windows denied disk trace access (5). Check trace permissions",StringComparison.Ordinal)=>
                "Windows denied disk tracing even with elevation. Check trace permissions on this host before restarting ECC.",
            "Performance" when detail.StartsWith("Disk capture Unavailable: Windows denied disk trace access (5).",StringComparison.Ordinal)=>
                "Windows denied disk tracing. Restart ECC as administrator to enable per-server disk readings.",
            "Performance" when detail.StartsWith("Disk capture CleanupPending",StringComparison.Ordinal)=>
                "ECC is waiting for Windows to release the previous disk trace. Check Performance again after cleanup.",
            "Performance" when detail.StartsWith("Disk capture",StringComparison.Ordinal)=>
                "Per-server disk tracing is unavailable. Check Performance for the disk capture status. Missing readings are unknown.",
            "Performance · Sensors" when detail.StartsWith("CPU temperature status NeedsDriver.",StringComparison.Ordinal)=>
                "CPU temperature requires the PawnIO driver. Check CPU sensor setup in Performance.",
            "Performance · Sensors" when detail.StartsWith("CPU temperature status CpuNotDetected.",StringComparison.Ordinal)=>
                "No CPU temperature source was detected. Run Check CPU Sensors.bat on the ECC host.",
            "Performance · Sensors" when detail.StartsWith("CPU temperature status FxSensorUnavailable.",StringComparison.Ordinal)=>
                "The AMD FX temperature sensor did not return a reading. Check CPU sensor diagnostics in Performance.",
            "Performance · Sensors" when detail.StartsWith("CPU temperature status CleanupPending.",StringComparison.Ordinal)=>
                "CPU sensor cleanup is pending. ECC will retry releasing the previous probe.",
            "Performance · Sensors"=>"Hardware readings are incomplete. Check CPU sensor setup and device access in Performance.",
            "AI metrics" when detail.StartsWith("Local Ollama model list timed out",StringComparison.Ordinal)=>
                "The local model list timed out. Check whether Ollama is running and reachable.",
            "Server Control" when detail.StartsWith("Invalid worker reply",StringComparison.Ordinal)=>
                "Unreadable worker reply. ECC is checking server ownership. Wait for status before retrying.",
            "Server Control"=>"ECC could not confirm server status. Check the server process before retrying.",
            "Operations"=>"Check Operations history before repeating a scheduled action.",
            "ECC Updates"=>"Update interrupted. Review the update history and installed version before retrying.",
            "Performance"=>"Check available memory, disk space and sensor status in Performance before starting another server.",
            _ when safeArea.StartsWith("Discord",StringComparison.Ordinal)&&
                (safeArea.Contains("Send",StringComparison.Ordinal)||detail.Contains("delivery",StringComparison.OrdinalIgnoreCase)||
                 detail.Contains("announcement",StringComparison.OrdinalIgnoreCase)||detail.Contains("webhook receipt",StringComparison.OrdinalIgnoreCase))=>
                "Discord delivery is unconfirmed. Check the destination and bot permissions before sending again.",
            _ when safeArea.StartsWith("Discord",StringComparison.Ordinal)=>
                "Review Discord status, permissions and bot settings in Live Logs before retrying.",
            _ when safeArea.StartsWith("Game tools",StringComparison.Ordinal)&&
                (detail.StartsWith("Downloader login expired",StringComparison.Ordinal)||detail.StartsWith("Downloader timed out.",StringComparison.Ordinal)||
                 detail.StartsWith("Downloader login was rejected",StringComparison.Ordinal)||
                 detail.StartsWith("Downloader authorization",StringComparison.Ordinal))=>
                "Downloader approval was not confirmed. Check the saved login and finish browser approval before it expires.",
            _ when detail.Contains("backup",StringComparison.OrdinalIgnoreCase)=>
                "Check free space and verify the backup before retrying. Keep the original files until recovery is confirmed.",
            _ when safeArea.StartsWith("Game tools",StringComparison.Ordinal)&&
                (safeArea.Contains("Download",StringComparison.Ordinal)||detail.Contains("download",StringComparison.OrdinalIgnoreCase))=>
                "Download interrupted. Check connectivity, authorization and free space before retrying in Game Tools.",
            _ when safeArea.StartsWith("Config Editor",StringComparison.Ordinal)=>
                "Check configuration syntax, file permissions and the selected profile. Review saved revisions before restoring.",
            "Shutdown"=>"ECC could not confirm shutdown. Check the running server list and pending saves before closing.",
            "ServerBridge.ps1" when detail.Contains("Read-DesktopLogs",StringComparison.Ordinal)=>"Game log reading failed. Check the log path and file access in Server Manager.",
            "ServerBridge.ps1" when detail.Contains("LoadProfile",StringComparison.Ordinal)=>"The server profile could not be loaded. Run Verify in Profiles before retrying.",
            "ServerBridge.ps1"=>"Server monitoring could not confirm the latest state. Open Journal and check the named worker step before retrying.",
            _ when safeArea.StartsWith("Global Settings",StringComparison.Ordinal)||safeArea.StartsWith("Settings",StringComparison.Ordinal)=>
                "Settings could not be confirmed. Reopen Settings and check the saved values and Config folder permissions.",
            _ when safeArea.StartsWith("Server Control · ",StringComparison.Ordinal)=>detail switch {
                "Server control is closing or recovering."=>"Action blocked during shutdown or recovery. Check Recovery in the footer before retrying.",
                "An operation is already pending for this server."=>"Wait for the current operation to finish before retrying.",
                "Server queue is full. Wait for an operation to finish."=>"Server queue full. Wait for an operation to finish.",
                _ when safeArea.StartsWith("Server Control · Start",StringComparison.Ordinal)=>
                    "Start unconfirmed. Check the server process, launch settings and Live Logs before trying again.",
                _=>"Check server status and the server log before repeating this action."
            },
            _=>level=="ERROR"?"Completion unconfirmed. Check the affected view before retrying. Open Journal beside Live Logs for recent activity.":"Check the affected view and recent activity in Journal beside Live Logs."
        };
        if(level=="ERROR" && safeArea.StartsWith("Profiles · Join",StringComparison.Ordinal)){
            message=JoinFailure(detail)+" Open Server Control to retry.";
        }
        Notify(level,message,safeArea+suffix,coalesce:true);
    }

    private static readonly System.Text.RegularExpressions.Regex Secret=new(
        @"https?://|(?:password|passwd|secret|token|authorization|api[_-]?key|webhook|device[_-]?code)[""''\s]*[:=]|bearer\s+|[A-Z]:[\\/]|\\\\",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase|System.Text.RegularExpressions.RegexOptions.CultureInvariant|System.Text.RegularExpressions.RegexOptions.NonBacktracking);
    private static bool Sensitive(string value)=>Secret.IsMatch(value);
    private static readonly string[] ToolCompletions=[" Apply "," Restore "," Install "," Download "," ServerUpdate ",
        " UpdateMod "," DownloaderReauthorize "," DownloaderUpdate "," Enable "," Disable "," Uninstall "," Import "," Add "];
    private static string Clean(string value,int limit)=>
        (value.Length<=limit?value:value[..limit]+"…").Replace('\r',' ').Replace('\n',' ');

    internal static void Log(string level,string area,string detail,double? ms=null)
    {
        if(level=="DEBUG"&&!DebugEnabled)return;
        var trace=Volatile.Read(ref current);
        if(trace==null)return;
        trace.Enqueue(level,area,detail,ms);
    }

    // Only internally described worker spans may supply literal text to the recording.
    private static void Known(string level,string area,string detail,double? ms=null){
        if(level=="DEBUG"&&!DebugEnabled)return;
        Volatile.Read(ref current)?.Enqueue(level,area,detail,ms,true);
    }

    private void Enqueue(string level,string area,string detail,double? ms,bool known=false)
    {
        switch(level){
            case "ERROR":Interlocked.Increment(ref errors);break;
            case "WARN":Interlocked.Increment(ref warnings);break;
            case "CONTEXT":Interlocked.Increment(ref context);break;
            case "PERF":Interlocked.Increment(ref performance);break;
            case "DEBUG":Interlocked.Increment(ref debug);break;
        }
        bool critical=level=="ERROR"||area=="Shutdown";
        area=Clean(area,128);
        if(Sensitive(area))area="Desktop";
        if(Sensitive(detail)){detail="Sensitive diagnostic data withheld.";known=false;}
        // The status and transport failure paths already show a dedicated warning.
        // Keep the full journal entry without sending a second generic UI alert.
        bool reportedByControl=area.StartsWith("Server Control · Status · request ",StringComparison.Ordinal)
            || detail.StartsWith("Worker communication failed (",StringComparison.Ordinal);
        if(level is "WARN" or "ERROR" && !reportedByControl)Alert(level,area,detail);
        if(reportedByControl && level is "WARN" or "ERROR"){
            ObserveIncident(level,"Server Control","Communication interrupted. Check ownership before repeating a command.");
            Remember(level,"Server Control","Communication interrupted. Check ownership before repeating a command.");
        }
        const string approval="Downloader approval is pending. Finish browser approval before the code expires.";
        if(area.StartsWith("Game tools · Hytale ",StringComparison.Ordinal)&&
           (level=="ERROR"||level=="CONTEXT"&&detail=="The local game tool completed.")){
            ClearWarning(area,approval);
        }
        if(level=="CONTEXT"){
            // Use a short allowlist. Reading state, queuing work and rendering
            // progress must not be reported as completion.
            string? completion=detail switch {
                "Server worker confirmed the operation." when area.StartsWith("Server Control · ",StringComparison.Ordinal)&&
                    !area.StartsWith("Server Control · Preflight ",StringComparison.Ordinal)&&
                    !area.StartsWith("Server Control · Transport ",StringComparison.Ordinal)=>detail,
                "Local storage confirmed the write." when area.StartsWith("Config Editor · ",StringComparison.Ordinal)||
                    area.StartsWith("Profiles · ",StringComparison.Ordinal)=>detail,
                "Confirmed the settings write by reading the saved file." when area.StartsWith("Global Settings",StringComparison.Ordinal)=>detail,
                "Discord confirmed delivery to the configured channel." or "Discord confirmed webhook delivery." when area=="Discord"=>detail,
                "Updated desktop opened and user data was confirmed." when area=="ECC Updates"=>detail,
                "The local game tool completed." when area.StartsWith("Game tools · ",StringComparison.Ordinal)&&
                    ToolCompletions.Any(op=>area.Contains(op,StringComparison.Ordinal))=>detail,
                _=>null
            };
            if(completion!=null)ObserveIncident(level,area,completion);
            if(detail=="Downloader is waiting for device approval."&&area.StartsWith("Game tools · Hytale ",StringComparison.Ordinal))
                ObserveIncident("WARN",area,approval);
        }
        if(level is "DEBUG" or "PERF" or "CONTEXT"){
            if(known && DesktopPreferences.Recording){
                Remember(level,area,detail,ms);
            }else if(area.StartsWith("Server monitor · [",StringComparison.Ordinal) &&
               area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-".Contains(c)) &&
               (detail is "Game process verified." or "Game exited. Launcher still owned. New starts blocked." or
                 "All owned processes exited." or "Game identity not confirmed. Save and stop withheld." ||
                (detail.Length<=1024 && System.Text.RegularExpressions.Regex.IsMatch(detail,
                  @"\AOwned process check(?: took [0-9., ]+ ms\.|: [a-zA-Z0-9_.-]+\.exe PID [0-9]+ \[(?:game|launcher|unclassified)\](?:; [a-zA-Z0-9_.-]+\.exe PID [0-9]+ \[(?:game|launcher|unclassified)\])*)\z")))){
                Remember(level,area,detail,ms);
            }else if(area.StartsWith("Server Control · ",StringComparison.Ordinal) &&
               area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-".Contains(c))){
                Remember(level,area,detail switch {
                    "Server worker confirmed the operation."=>"Server worker confirmed the operation.",
                    "Waiting before sending the stop command." or
                    "Waiting for the game, backups and launcher to exit." or
                    "Exit timed out. Check the game log and launcher console." or
                    "Exit unconfirmed. Check the game log and launcher console."=>detail,
                    _ when detail.StartsWith("Queued for the server worker.",StringComparison.Ordinal)=>"Queued for the server worker. Checking ownership.",
                    _ when level=="PERF"=>"Total request time, including time waiting for server access.",
                    _=>"Server request activity."
                },ms);
            }else if(level=="PERF" && area=="Live Logs"){
                Remember(level,area,"Slowest status check in this sampling period.",ms);
            }else if(area is "Recovery" or "Startup" or "Shutdown" or "Minecraft observer" &&
                level=="CONTEXT"){
                Remember(level,area,detail switch {
                    "Closing the desktop session."=>"Closing the desktop session.",
                    "Operator resumed automatic actions. No previous process was adopted."=>"Automatic actions resumed. No previous process was adopted.",
                    _ when area=="Minecraft observer"=>"The independent Minecraft reader detected game activity.",
                    _=>"Desktop session status changed."
                });
            }else if(DesktopPreferences.Recording){
                var safeArea=area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c))?area:"Desktop";
                Remember(level,safeArea,level switch {
                    _ when area=="Navigation" && detail is "Started an optional page transition." or
                        "The selected page opened. Live Logs remain in place." or
                        "Navigation preview enabled for this session. Reduced motion still applies." or
                        "Navigation preview disabled." or "Section transition including presentation"=>detail,
                    _ when area=="Appearance" && detail is "Switching the desktop palette." or
                        "Restored the saved palette." or "Previewing a palette. Save to keep it." or
                        "Updated palette properties and notified listeners."=>detail,
                    _ when area=="Performance" && detail is "Changed performance drive selection" or
                        "Previewing proposed time compression" or "Restored default time compression" or
                        "Paused graph display while collecting samples" or "Resumed live graph display"=>detail,
                    "PERF" when area=="Performance" && detail.StartsWith("Rendered performance charts",StringComparison.Ordinal)=>
                        "Total drawing time for the visible charts, excluding waits between frames.",
                    "PERF" when area=="LAN console" && detail.EndsWith("Longest interval",StringComparison.Ordinal)=>
                        "Longest interval between browser frame callbacks in this sample.",
                    "DEBUG" when area=="LAN console" && detail.StartsWith("Browser device ",StringComparison.Ordinal)=>
                        "Received a bounded browser diagnostics summary.",
                    "CONTEXT" when area=="LAN console" && detail.Contains(" Performance activity updates on the client.",StringComparison.Ordinal)=>
                        "The browser updated its Performance view using host readings.",
                    "CONTEXT" when area=="LAN console" && detail.Contains(" Navigation activity updates on the client.",StringComparison.Ordinal)=>
                        "The browser changed its navigation preview or opened another page.",
                    "CONTEXT" when area=="LAN console" && detail.Contains(" Browser activity updates on the client.",StringComparison.Ordinal)=>
                        "The browser reported local interface activity. Check server commands separately.",
                    "CONTEXT" when detail=="Profile maintenance result · Player connection details read"=>"Player connection details read. The server was not changed.",
                    "DEBUG" when detail=="Request received. Waiting for access to local files."=>detail,
                    "PERF" when area.StartsWith("Profiles · Join",StringComparison.Ordinal)=>"Time spent waiting for and reading player connection settings.",
                    "PERF" when detail is "Rendered performance charts" or "Rendered profile history" or
                        "Rendered 30-minute graph and statistics" or "Process tree and disk sample" or
                        "Slowest ten-minute sparkline refresh since the previous report" or
                        "Local AI status check completed" or "Long UI task"=>detail,
                    "PERF" when area=="Frame timing" && detail.StartsWith("Startup sample.",StringComparison.Ordinal)=>"Longest wait for a frame during interface startup.",
                    "PERF" when area=="Frame timing" && detail.StartsWith("Resize sample.",StringComparison.Ordinal)=>"Longest wait for a frame during resize.",
                    "PERF" when area=="Frame timing" && detail.StartsWith("Interaction sample.",StringComparison.Ordinal)=>"Longest wait for a frame during interaction.",
                    "PERF" when area=="LiveLogs" && detail.StartsWith("Rendered ",StringComparison.Ordinal)=>"Time spent rendering incoming log rows.",
                    "PERF" when area=="Desktop recording"=>"Time spent writing and flushing recording data.",
                    "PERF" when area=="Performance" && detail.StartsWith("Delivered ",StringComparison.Ordinal)=>"Slowest host collection in the latest interval.",
                    "PERF" when area.Contains("frame",StringComparison.OrdinalIgnoreCase) || detail.Contains("frame",StringComparison.OrdinalIgnoreCase) =>"Frame processing time.",
                    "PERF"=>"Operation duration.",
                    "DEBUG"=>"Diagnostic checkpoint reached.",
                    _ when detail.StartsWith("Queued ",StringComparison.Ordinal)=>"Work queued for the background worker.",
                    _ when detail.StartsWith("Loaded ",StringComparison.Ordinal)=>"Finished loading local data.",
                    _=>"Operation status changed."
                },ms);
            }
        }
        if(!critical&&Interlocked.Increment(ref regular)>RegularLimit){
            Interlocked.Decrement(ref regular);
            Interlocked.Increment(ref dropped);
            return;
        }
        detail=Clean(detail,1024);
        var timing=ms.HasValue && (ms>0 || level=="PERF")?$" | {ms:F1} ms":"";
        var line=$"{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss.fff zzz} [{level}] {area} | {detail}{timing}";
        Interlocked.Increment(ref pending);
        if(!events.Writer.TryWrite(new(line,critical))){
            Interlocked.Decrement(ref pending);
            if(!critical)Interlocked.Decrement(ref regular);
            if(level=="ERROR")Interlocked.Increment(ref droppedErrors);
            Interlocked.Increment(ref dropped);
        }
    }

    internal static string Context(string name, int id,JsonElement payload)
    {
        var prefix=payload.ValueKind==JsonValueKind.Object && payload.TryGetProperty("prefix",out var p) &&
            p.ValueKind==JsonValueKind.String?p.GetString():null;
        var which=prefix is {Length:>0 and <=32} && prefix.All(c=>char.IsAsciiLetterOrDigit(c)||c=='_'||c=='-')?$" for [{prefix}]":"";
        return $"{name}{which} · request {id}";
    }

    // Never copy arbitrary worker keys into the journal. Report inclusive timings, since calls can nest.
    private static (string file,string label) DescribeSpan(string key)=>key switch {
        "Import.PerformanceHistory"=>("PerformanceHistory.psm1","Loaded the performance history and graph engine"),
        "Import.DiskTraceSession"=>("DiskTraceSession.psm1","Loaded the disk trace and accounting engine"),
        "Sampler.ContinuousProfileDiskCapture"=>("ContinuousProfileDiskCapture.cs","Collected completed disk capture intervals"),
        "Sampler.DiskProcessIdentity"=>("DiskProcessIdentity.cs","Checked the process identity before assigning disk usage"),
        "Sampler.DiskTraceCorrelation"=>("DiskTraceCorrelation.cs","Matched delivered disk events to the sampling interval"),
        "Sampler.DiskTraceDecoder"=>("DiskTraceDecoder.cs","Decoded a sampled disk event"),
        "Sampler.DiskTraceSession"=>("DiskTraceSession.cs","Requested a Windows disk trace"),
        "Sampler.PerformanceGraph"=>("PerformanceGraph.cs","Refreshed graph history"),
        "Sampler.PerformanceHistory"=>("PerformanceHistory.cs","Looked up a recorded performance metric"),
        "Sampler.ProfileDiskCapture"=>("ProfileDiskCapture.cs","Finished a profile disk measurement"),
        "Sampler.RollingProfileDiskAccounting"=>("RollingProfileDiskAccounting.cs","Evaluated the rolling disk totals"),
        "Import.ActivityDebug"=>("ActivityDebug.psm1","Loaded the activity debug module"),
        "Import.ApiOutcome"=>("ApiOutcome.psm1","Loaded the api outcome module"),
        "Import.CatalogCache"=>("CatalogCache.psm1","Loaded the catalog cache module"),
        "Import.Commands"=>("Commands.psm1","Loaded the commands module"),
        "Import.ConfigDocuments"=>("ConfigDocuments.psm1","Loaded the config documents module"),
        "Import.DiagnosticPolicy"=>("DiagnosticPolicy.psm1","Loaded the diagnostic policy module"),
        "Import.Diagnostics"=>("Diagnostics.psm1","Loaded the diagnostics module"),
        "Import.DiscordListener"=>("DiscordListener.psm1","Loaded the discord listener module"),
        "Import.HardwareMetrics"=>("HardwareMetrics.psm1","Loaded the hardware metrics module"),
        "Import.HttpResources"=>("HttpResources.psm1","Loaded the http resources module"),
        "Import.HytaleDeviceAuth"=>("HytaleDeviceAuth.psm1","Loaded the hytale device auth module"),
        "Import.HytaleManagement"=>("HytaleManagement.psm1","Loaded the hytale management module"),
        "Import.NativeOutcome"=>("NativeOutcome.psm1","Loaded the native outcome module"),
        "Import.Operations"=>("Operations.psm1","Loaded the operations module"),
        "Import.PriorityLaunchJob"=>("PriorityLaunchJob.psm1","Loaded the priority launch job module"),
        "Import.ProcessPriority"=>("ProcessPriority.psm1","Loaded the process priority module"),
        "Import.ProfileManager"=>("ProfileManager.psm1","Loaded the profile manager module"),
        "Import.ProfileStore"=>("ProfileStore.psm1","Loaded the profile store module"),
        "Import.PzLifecycleRequests"=>("PzLifecycleRequests.psm1","Loaded the pz lifecycle requests module"),
        "Import.PzLifecycleWorker"=>("PzLifecycleWorker.psm1","Loaded the pz lifecycle worker module"),
        "Import.PzModCatalog"=>("PzModCatalog.psm1","Loaded the pz mod catalog module"),
        "Import.ReadinessEvidence"=>("ReadinessEvidence.psm1","Loaded the readiness evidence module"),
        "Import.ServerDiscovery"=>("ServerDiscovery.psm1","Loaded the server discovery module"),
        "Import.ServerManager"=>("ServerManager.psm1","Loaded the server manager module"),
        "Import.SettingsStore"=>("SettingsStore.psm1","Loaded the settings store module"),
        "Import.TcpCommandOutcome"=>("TcpCommandOutcome.psm1","Loaded the tcp command outcome module"),
        "Import.Transcript"=>("Transcript.psm1","Loaded the transcript module"),
        "Import.TranscriptCapture"=>("TranscriptCapture.psm1","Loaded the transcript capture module"),
        "Import.UiTheme"=>("UiTheme.psm1","Loaded the ui theme module"),
        "BoundedLogReader.Read"=>("BoundedLogReader.cs","Read a bounded portion of the log"),
        "ConfigFiles.Read"=>("ConfigFiles.cs","Read and fingerprinted the local file"),
        "ConfigFiles.Save"=>("ConfigFiles.cs","Saved an existing file"),
        "ConfigFiles.Create"=>("ConfigFiles.cs","Created a local file"),
        "ConfigFiles.Remove"=>("ConfigFiles.cs","Archived a removed file"),
        "LaunchTokens.Tokenize"=>("LaunchTokens.cs","Parsed the launch arguments"),
        "ManagedOutputCapture.Start"=>("ManagedOutputCapture.cs","Started capturing server output"),
        "ManagedOutputCapture.CompleteCapture"=>("ManagedOutputCapture.cs","Finished capturing server output"),
        "PriorityLaunchJob.StartSuspended"=>("PriorityLaunchJob.cs","Prepared the owned process before launch"),
        "PzCommandWrite.Join"=>("PzCommandWrite.cs","Waited for the Project Zomboid command writer"),
        "PzLifecycleCountdown.Admit"=>("PzLifecycleCountdown.cs","Checked the Project Zomboid countdown"),
        "PzPlayerQuery.Poll"=>("PzPlayerQuery.cs","Checked for a Project Zomboid player query result"),
        "Read-EccCatalogCache"=>("CatalogCache.psm1","Read the requested ECC catalog"),
        "Write-EccCatalogCache"=>("CatalogCache.psm1","Updated the ECC catalog cache"),
        "Get-EccTheme"=>("UiTheme.psm1","Selected the presentation theme"),
        "Invoke-DesktopAutomation"=>("Automation.ps1","Checked automatic server actions"),
        "Get-DesktopCommandCatalog"=>("CommandBridge.ps1","Read the command and item catalog"),
        "Invoke-DesktopImages"=>("DesktopImages.ps1","Handled local preview image discovery, repair or cancellation"),
        "Add-DesktopThumbnail"=>("DesktopImages.ps1","Prepared catalog thumbnails for the requested page"),
        "PackReader.Extract"=>("PzImagePack.cs","Extracted Project Zomboid preview sprites from local texture packs"),
        "Get-DesktopPlayers"=>("CommandBridge.ps1","Looked up players for the selected server"),
        "Test-DesktopTransport"=>("CommandBridge.ps1","Checked the running server connection without sending a command"),
        "ConfigFilesFor"=>("ConfigBridge.ps1","Located supported configuration files"),
        "OpenConfig"=>("ConfigBridge.ps1","Processed the selected configuration file"),
        "Invoke-DesktopCrashTick"=>("CrashPolicy.ps1","Checked pending automatic restarts"),
        "Invoke-DesktopCredentials"=>("Credentials.ps1","Checked connection settings and applied only requested changes"),
        "Invoke-DesktopDiscordRequest"=>("DiscordBridge.ps1","Processed a Discord request"),
        "Resolve-DesktopDiscordMessage"=>("DiscordRules.ps1","Checked Discord reply and routing rules"),
        "Complete-DesktopDiscordResponse"=>("DiscordTemplates.ps1","Prepared the Discord operation result"),
        "Lookup"=>("GameToolsBridge.ps1","Checked the selected game profile"),
        "MinecraftInventory"=>("GameToolsBridge.ps1","Read local Minecraft mod names and enabled states without changing the pack"),
        "Get-MinecraftLayout"=>("MinecraftInventory.ps1","Checked the Minecraft loader, game version and existing pack markers"),
        "Read-MinecraftMarker"=>("MinecraftInventory.ps1","Read a local pack manifest without running the server"),
        "Compare-EccPackReleases"=>("ModProvider.ps1","Compared recorded pack identity against CurseForge server releases"),
        "Set-SptReceiptLinks"=>("SptMods.ps1","Checked SPT installation receipts and mod entry points for Forge matches"),
        "Invoke-EccModStage"=>("ModStaging.ps1","Verified the mod package and staged its files outside the game"),
        "Get-EccModHistory"=>("ModHistory.ps1","Checked mod recovery records for the selected profile"),
        "Invoke-SptMods"=>("SptMods.ps1","Checked the SPT installation and processed the selected mod action"),
        "SptForgeTransfer"=>("SptForge.ps1","Requested the selected SPT archive for verification in Downloads"),
        "SptForgeMetadata"=>("SptForge.ps1","Requested public SPT mod and release details from The Forge"),
        "Read-ModApi"=>("ModProvider.ps1","Requested CurseForge project or release information"),
        "Save-ModTransfer"=>("ModProvider.ps1","Downloaded and checked a CurseForge file before installation"),
        "Verify-LocalModJar"=>("ModProvider.ps1","Checked the selected local JAR against its published release"),
        "Assert-ModJar"=>("ModProvider.ps1","Checked the mod archive, descriptor checksum and server loader compatibility"),
        "Assert-ModInstallState"=>("ModProvider.ps1","Rechecked the loader, disabled files and installed dependencies before publishing mods"),
        "Invoke-EccModProvider"=>("ModProvider.ps1","Processed a mod catalog, install or recovery request"),
        "Remove-EccModStage"=>("ModStaging.ps1","Cleaned the temporary mod download folder"),
        "Invoke-EccModTransaction"=>("ModTransaction.ps1","Checked the stopped profile and applied the verified mod files"),
        "Restore-EccModTransaction"=>("ModTransaction.ps1","Restored mod files after checking for newer edits"),
        "Get-PzInventory"=>("PzWorkshop.ps1","Matched Project Zomboid mod files to the server INI and Steam Workshop IDs"),
        "Set-PzMod"=>("PzChanges.ps1","Updated the selected Project Zomboid profile's mod configuration"),
        "Add-PzSelection"=>("PzChanges.ps1","Applied selected mod IDs and Workshop subscriptions to the server INI"),
        "Import-PzLocal"=>("PzImport.ps1","Checked the selected local mod package and its metadata"),
        "Search-PzMarket"=>("PzMarket.ps1","Searched Steam Workshop for Project Zomboid"),
        "Read-PzSteam"=>("PzMarket.ps1","Requested public Project Zomboid metadata from Steam"),
        "Get-PzMarketItem"=>("PzMarket.ps1","Checked the Steam Workshop item and published mod IDs"),
        "Hytale"=>("GameToolsBridge.ps1","Ran the selected Hytale tool"),
        "Fika"=>("GameToolsBridge.ps1","Processed the Fika manager request"),
        "LocalPath"=>("LocalGuards.ps1","Validated local file access"),
        "Invoke-DesktopLauncher"=>("ManagedLauncher.ps1","Checked the managed server launcher"),
        "Invoke-DesktopPlayerPolicy"=>("PlayerPolicy.ps1","Checked player activity and idle shutdown rules"),
        "ReadProfiles"=>("ProfileBridge.ps1","Read the saved profile library"),
        "CommitProfile"=>("ProfileBridge.ps1","Wrote and verified a profile"),
        "Invoke-Recovery"=>("ProfileBridge.ps1","Processed profile recovery"),
        "Update-ProfileIdentity"=>("ProfileIdentity.ps1","Coordinated profile and schedule changes"),
        "Invoke-DesktopVerification"=>("ProfileVerification.ps1","Ran the selected profile checks"),
        "Find-DesktopProfileResources"=>("ProfileDiscovery.ps1","Looked for local launch files, Java, configuration and logs"),
        "Invoke-DesktopRoutine"=>("RoutinePolicy.ps1","Checked scheduled server maintenance"),
        "Invoke-DesktopSchedule"=>("ScheduleStore.ps1","Checked the operations queue and schedules"),
        "LoadProfile"=>("ServerBridge.ps1","Validated the server profile before use"),
        "Execute"=>("ServerBridge.ps1","Processed a server request"),
        "Read-DesktopLogs"=>("ServerBridge.ps1","Read new server output"),
        "Send-DesktopServerMessage"=>("ServerMessages.ps1","Processed a server message or command"),
        "Invoke-SettingsRequest"=>("SettingsBridge.ps1","Processed local ECC settings"),
        "InstrumentationFailure"=>("WorkerTiming.ps1","Collected script timings"),
        _=>("","")
    };
    private static readonly Dictionary<string,(long start,long calls,double ms,double peak)> totals=new();
    internal static void Spans(JsonElement reply,string area,bool background){
        if(!reply.TryGetProperty("work",out var spans)||spans.ValueKind!=JsonValueKind.Object)return;
        foreach(var entry in spans.EnumerateObject()){
            var (file,label)=DescribeSpan(entry.Name);
            var value=entry.Value;
            if(file.Length==0||value.ValueKind!=JsonValueKind.Object||
               !value.TryGetProperty("calls",out var c)||c.ValueKind!=JsonValueKind.Number||!c.TryGetInt32(out int calls)||
               !value.TryGetProperty("errors",out var e)||e.ValueKind!=JsonValueKind.Number||!e.TryGetInt32(out int errors)||
               !value.TryGetProperty("ms",out var d)||d.ValueKind!=JsonValueKind.Number||!d.TryGetDouble(out var ms)||!double.IsFinite(ms))continue;
            long count=calls;
            double peak=ms;
            if(background&&errors==0&&ms<100){
                lock(totals){
                    long now=Environment.TickCount64;
                    if(!totals.TryGetValue(entry.Name,out var total))total=(now-30000,0,0,0);
                    count+=total.calls;ms+=total.ms;peak=Math.Max(peak,total.peak);
                    if(now-total.start<30000){
                        totals[entry.Name]=(total.start,count,ms,peak);
                        continue;
                    }
                    totals[entry.Name]=(now,0,0,0);
                }
            }
            ReportSpan(area,entry.Name,count,errors,ms,peak);
        }
    }
    private static void ReportSpan(string area,string name,long count,int errors,double ms,double peak){
        var (file,label)=DescribeSpan(name);
        Known("DEBUG",area,$"{file} · {name} ran {count} time(s).");
        if(errors>0)Log("ERROR",area,$"{file} · {name} raised {errors} error(s). Check the related request result.");
        Known("CONTEXT",area,errors==0?label+".":$"{file} could not finish all calls. Check the related request before retrying.");
        Known("PERF",area,$"{file} · {name} · {count} call(s), slowest batch {peak:F1} ms. Inclusive time",ms);
    }
    // Use the request's existing correlation area. No raw worker messages, command lines or paths.
    internal static void Worker(JsonElement reply,string area,string script)
    {
        if(!System.Text.RegularExpressions.Regex.IsMatch(script,@"\A[A-Za-z0-9_-]{1,64}\.ps1\z"))script="Worker.ps1";
        Spans(reply,area,false);
        bool ok=reply.TryGetProperty("ok",out var flag)&&flag.ValueKind==JsonValueKind.True;
        if(!reply.TryGetProperty("workerMs",out var total)||total.ValueKind!=JsonValueKind.Number||
           !total.TryGetDouble(out var elapsed)||!double.IsFinite(elapsed)||elapsed<0){
            if(!ok && area.StartsWith("Profiles · Join",StringComparison.Ordinal))
                Log("ERROR",area,JoinFailure(reply.TryGetProperty("error",out var failure)&&failure.ValueKind==JsonValueKind.String?failure.GetString():null));
            Log("WARN",area,script+" returned no usable duration. Check that the worker matches the installed host.");
            return;
        }
        bool ready=reply.TryGetProperty("setupMs",out var setup)&&setup.ValueKind==JsonValueKind.Number;
        double start=ready?Math.Clamp(setup.GetDouble(),0,elapsed):0;
        Known("DEBUG",area,script+(ready?" reached the requested operation.":" stopped before setup finished."));
        string job=script switch {
            "CommandCatalog.ps1"=>"Reading the command and item catalog",
            "GameToolsBridge.ps1"=>"Running the selected game tool",
            "ConfigBridge.ps1"=>"Processing the server configuration",
            "ProfileBridge.ps1"=>"Processing local server profiles",
            "SettingsBridge.ps1"=>"Processing ECC settings",
            _=>"Processing the local request"
        };
        if(!ok && area.StartsWith("Profiles · Join",StringComparison.Ordinal))
            Known("ERROR",area,JoinFailure(reply.TryGetProperty("error",out var reason)&&reason.ValueKind==JsonValueKind.String?reason.GetString():null));
        else Known(ok?"CONTEXT":"ERROR",area,job+(ok?" finished.":" failed. Review the request result before retrying."));
        Known("PERF",area,script+(ready?$" setup {start:F1} ms, operation {elapsed-start:F1} ms.":" setup interrupted.")+" Total script time before reply encoding",elapsed);
    }
    internal static void Server(string area,string action,JsonElement reply,long waited,Stopwatch clock,int count)
    {
        var ok=reply.GetProperty("ok").GetBoolean();
        if(action=="Status"){
            pollCount++;lines+=count;
            slowest=Math.Max(slowest,clock.ElapsedMilliseconds);
            long now=Environment.TickCount64;
            if(now-lastReport>=30000){
                Log("PERF","Live Logs",$"Checked server status {pollCount} times and returned {lines} lines. Slowest check",slowest);
                pollCount=lines=slowest=0;lastReport=now;
            }
            if(ok && clock.ElapsedMilliseconds<200)return;
        }
        if(!ok)Log("ERROR",area,reply.GetProperty("error").GetString()??"Worker refused the request.");
        else if(action=="Send" && reply.TryGetProperty("result",out var result) && result.TryGetProperty("route",out var route))
            Log("CONTEXT",area,"Delivery confirmed by "+route.GetString()+". This does not confirm that a player saw the message.");
        else if(action!="Status")Log("CONTEXT",area,"Server worker confirmed the operation.");
        string parts="";
        if(reply.TryGetProperty("timings",out var t)){
            if(t.TryGetProperty("operationMs",out var op) && op.TryGetDouble(out var opMs))parts+=$" Server work {opMs:F1} ms.";
            if(t.TryGetProperty("logMs",out var log) && log.TryGetDouble(out var logMs))parts+=$" Reading output {logMs:F1} ms.";
        }
        Log("PERF",area,$"Waited {waited} ms for server access.{parts} Returned {count} log line(s). Total",clock.Elapsed.TotalMilliseconds);
    }

    private async Task WriteLoop(string dir)
    {
        var name=$"Desktop-{DateTime.UtcNow:yyyyMMdd-HHmmssfff}-{Environment.ProcessId}";
        int part=0,retryMs=100,count=0,normal=0;
        long reported=0,reportedErrors=0;
        var batch=new StringBuilder(32768);
        try{
            while(count>0||await events.Reader.WaitToReadAsync()){
                try{
                    Directory.CreateDirectory(dir);
                    // Each retry uses a fresh segment. A partially written batch
                    // may appear twice after recovery rather than silently vanish.
                    var path=Path.Combine(dir,$"{name}-{part++:D3}.log");
                    await using var stream=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.Read,32768,true);
                    await using var output=new StreamWriter(stream,new UTF8Encoding(false),16384);
                    do{
                        if(count==0){
                            batch.Clear();
                            while(count<256&&events.Reader.TryRead(out var entry)){
                                batch.AppendLine(entry.Text);
                                count++;
                                if(!entry.Critical)normal++;
                            }
                        }
                        bool recovering=state=="Retrying";
                        long lost=Interlocked.Read(ref dropped), errors=Interlocked.Read(ref droppedErrors);
                        string? warning=lost>reported?$"Queue full. Skipped {lost-reported} records including {errors-reportedErrors} errors. Total skipped this session: {lost}.":null;
                        const string restored="Desktop journal recovered. Retried pending records may overlap a partially written segment.";
                        if(recovering)await output.WriteLineAsync($"{DateTimeOffset.Now:O} [CONTEXT] Diagnostics | {restored}");
                        if(warning!=null)await output.WriteLineAsync($"{DateTimeOffset.Now:O} [WARN] Diagnostics | {warning}");
                        await output.WriteAsync(batch);
                        await output.FlushAsync();
                        Interlocked.Add(ref regular,-normal);
                        Interlocked.Add(ref pending,-count);
                        count=normal=0;
                        retryMs=100;
                        state="Healthy";
                        if(recovering)Notify("CONTEXT",restored);
                        if(warning!=null){
                            reported=lost;
                            reportedErrors=errors;
                            Notify("WARN",warning);
                        }
                    }while(stream.Position<4*1024*1024 && await events.Reader.WaitToReadAsync());
                    // Retention belongs to the reviewed cleanup flow. Rotation
                    // never removes a segment from this or an earlier session.
                }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or System.Security.SecurityException or NotSupportedException or ArgumentException){
                    Interlocked.Increment(ref failures);
                    if(state!="Retrying"){
                        state="Retrying";
                        var message=$"Desktop journal unavailable ({ex.GetType().Name}). Retrying in the background. Check free space and permissions.";
                        Notify("ERROR",message);
                        Console.Error.WriteLine(message);
                    }
                    if(Volatile.Read(ref closing)!=0)break;
                    // Retry immediately at shutdown so backoff does not consume
                    // the time reserved for flushing the final batch.
                    await closingSignal.WaitAsync(retryMs);
                    retryMs=Math.Min(1000,retryMs*2);
                }
            }
        }finally{
            state="Stopped";
            int left=Volatile.Read(ref pending);
            if(left>0)Console.Error.WriteLine($"Desktop journal stopped with {left} unconfirmed records.");
        }
    }

    public void Dispose()
    {
        if(Interlocked.Exchange(ref closing,1)!=0)return;
        lock(totals){
            foreach(var (name,batch) in totals)
                if(batch.calls>0)ReportSpan("Final worker totals",name,batch.calls,0,batch.ms,batch.peak);
            totals.Clear();
        }
        Enqueue("CONTEXT","Shutdown","Closing the desktop session.",null);
        events.Writer.TryComplete();
        closingSignal.Release();
        if(!writer.Wait(TimeSpan.FromSeconds(2)))
            Console.Error.WriteLine($"Desktop journal shutdown timed out with {Volatile.Read(ref pending)} unconfirmed records.");
    }
}
