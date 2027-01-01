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
    private readonly record struct Entry(string Text,bool Critical,long QueuedAt);
    // The disk queue and the REC buffer can lose different categories.
    // Counting a loss must never enqueue another event into the same sink.
    private sealed class LossCounts {
        private readonly long[] levels=new long[6];
        internal void Add(string level)=>Interlocked.Increment(ref levels[level switch {
            "DEBUG"=>0,"CONTEXT"=>1,"PERF"=>2,"ERROR"=>3,"WARN"=>4,_=>5}]);
        internal object Snapshot()=>new {DEBUG=Interlocked.Read(ref levels[0]),CONTEXT=Interlocked.Read(ref levels[1]),
            PERF=Interlocked.Read(ref levels[2]),ERROR=Interlocked.Read(ref levels[3]),WARN=Interlocked.Read(ref levels[4]),other=Interlocked.Read(ref levels[5])};
    }
    private readonly LossCounts fileLoss=new(),captureLoss=new();
    private long oldestPending,lastFlush;
    private bool captureClosed;
    private sealed record Notice(long id,long time,string level,string area,string detail,double? ms);
    private readonly Queue<Notice> notices=new(),recording=new(),journal=new();
    private long skipped;
    private void Remember(string level,string area,string detail,double? ms=null,bool alert=false,bool historyOnly=false){
        lock(notices){
            bool capture=DesktopPreferences.Recording&&!captureClosed;
            bool visible=!historyOnly&&(alert||capture);
            var row=new Notice(visible?++noticeId:0,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),level,area,detail,
                ms is double value && double.IsFinite(value)?Math.Round(value,1):null);
            if(journal.Count>=384)journal.Dequeue();
            journal.Enqueue(row);
            if(visible){
                if(notices.Count>=256)notices.Dequeue();
                notices.Enqueue(row);
            }
            if(capture){
                if(recording.Count>=256){captureLoss.Add(recording.Dequeue().level);Interlocked.Increment(ref skipped);}
                recording.Enqueue(row);
            }
        }
    }
    internal static void OpenRecordingCapture(){
        var trace=Volatile.Read(ref current);
        if(trace!=null)lock(trace.notices)trace.captureClosed=false;
    }
    internal static object[] TakeRecordingEvents(bool final=false){
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        lock(trace.notices){
            // Detach the last rows and stop capture under the same lock. Writer
            // health messages still reach the journal without feeding back into REC.
            if(final)trace.captureClosed=true;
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
    // Index fixed alert explanations before popup suppression.
    // Never retain the original error, request body or worker output here.
    private sealed record Change(string action,long time);
    private sealed record Cause(long firstTime,long time,string level,string detail,int? request){
        // Keep exact feedback links after repeated failures replace the Activity
        // row. Older snapshots omit this field and retain their latest request.
        public int[] earlierRequests {get;init;}=[];
        public Cause Repeat(long now,int? next){
            var earlier=earlierRequests;
            if(request!=next){
                var history=request is >0?earlier.Append(request.Value):earlier;
                earlier=history.Where(n=>n!=next).TakeLast(HistoryLimit-1).ToArray();
            }
            return this with {time=now,request=next,earlierRequests=earlier};
        }
    }
    private const int IncidentLimit=128,ReaderLimit=128,HistoryLimit=8;
    private static long sequence=Random.Shared.NextInt64(1L<<40,1L<<51);
    private static long NextRevision()=>Interlocked.Increment(ref sequence);
    private sealed record Incident(long id,string level,string area,string profile,string detail,long firstTime,long time,
        long count,long acknowledgedAt,long resolvedAt,Change[] history){
        internal int? Request {get;init;}
        public long revision {get;init;}=NextRevision();
        public bool unread {get;init;}=true;
        public Cause[] timeline {get;init;}=[];
        public string kind=>level=="CONTEXT"?"complete":
            area is "Performance · Host sampling" or "Performance · AI sampling" or "Performance · Sensors" ||
            detail.StartsWith("Player count unknown.",StringComparison.Ordinal)||
            area.StartsWith("Performance",StringComparison.Ordinal)&&
            (detail.Contains("reading",StringComparison.OrdinalIgnoreCase)||detail.Contains("Missing performance sample",StringComparison.Ordinal)||
             detail.Contains("disk trac",StringComparison.OrdinalIgnoreCase))?"missing":
            area=="Browser update admission"||detail.StartsWith("Finish recovery or shutdown",StringComparison.Ordinal)||
            detail.StartsWith("Action blocked",StringComparison.Ordinal)||detail.StartsWith("Run now refused",StringComparison.Ordinal)||
            detail.Contains("approval pending",StringComparison.OrdinalIgnoreCase)||detail.Contains("approval is pending",StringComparison.OrdinalIgnoreCase)||
            detail.Contains("not allowed",StringComparison.OrdinalIgnoreCase)||detail.Contains("No command was sent",StringComparison.OrdinalIgnoreCase)||
            detail.Contains("ECC refused to terminate",StringComparison.Ordinal)?"restriction":"action";
        public bool acknowledged=>acknowledgedAt!=0;
        public bool resolved=>resolvedAt!=0;
        public Incident Transition(string action,long now)=>this with {
            acknowledgedAt=action=="acknowledge"?now:action=="reopen"?0:acknowledgedAt,
            resolvedAt=action is "resolve" or "cleared"?now:action=="reopen"?0:resolvedAt,
            revision=NextRevision(),history=[..history.TakeLast(HistoryLimit-1),new Change(action,now)]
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
    private void ObserveIncident(string level,string area,string reason,int? correlation=null,bool sameAction=false){
        var request=StripRequest(ref area)??correlation;
        if(reason.Length>1024||reason.Any(char.IsControl)||Sensitive(reason))reason="Sensitive diagnostic data withheld.";
        if(!area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c)))area="Desktop";
        var key=(level,area,reason);
        lock(notices){
            long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            if(level!="CONTEXT"&&!incidents.ContainsKey(key)){
                var match=incidents.FirstOrDefault(p=>p.Value.area==area&&p.Value.level==level&&p.Value.timeline.Any(c=>c.detail==reason));
                if(match.Value==null&&sameAction&&request is >0)
                    match=incidents.FirstOrDefault(p=>p.Value.area==area&&p.Value.level==level&&!p.Value.resolved&&
                        p.Value.timeline.Any(c=>c.request==request||c.earlierRequests.Contains(request.Value)));
                if(match.Value!=null)key=match.Key;
            }
            var cause=new Cause(now,now,level,reason,request);
            if(incidents.TryGetValue(key,out var current)){
                if(current.timeline.FirstOrDefault(c=>c.detail==reason) is {} previous)cause=previous.Repeat(now,request);
                if(current.resolved&&level!="CONTEXT")current=current.Transition("reopen",now);
                incidents[key]=current with {count=current.count+1,time=now,resolvedAt=level=="CONTEXT"?now:0,Request=request,
                    revision=NextRevision(),timeline=[..current.timeline.Where(c=>c.detail!=reason).TakeLast(HistoryLimit-1),cause]};
                InvalidateReads(current.id);
                return;
            }
            if(incidents.Count>=IncidentLimit){
                // Retain open issues ahead of old resolutions and routine successes.
                var oldest=incidents.MinBy(pair=>(pair.Value.resolved?0:1,pair.Value.time,pair.Value.id));
                if(level=="CONTEXT"&&!oldest.Value.resolved)return;
                incidents.Remove(oldest.Key);
                InvalidateReads(oldest.Value.id);
                if(restoredLogins.TryGetValue(oldest.Value.profile,out var restored)&&restored==oldest.Value.detail)
                    restoredLogins.Remove(oldest.Value.profile);
                if(oldest.Value.area.StartsWith("Server Control · Login for [",StringComparison.Ordinal)&&
                   loginWarnings.TryGetValue(oldest.Value.profile,out var active)&&active.Message==oldest.Value.detail)
                    loginWarnings.Remove(oldest.Value.profile);
            }
            int start=area.LastIndexOf('[');
            string profile=start>=0&&area.EndsWith(']')?area[(start+1)..^1]:"";
            if(profile.Length>32||!profile.All(c=>char.IsAsciiLetterOrDigit(c)||c is '_' or '-'))profile="";
            incidents[key]=new(++incidentId,level,area,profile,reason,now,now,1,0,level=="CONTEXT"?now:0,[]){Request=request,timeline=[cause]};
            QueueSnapshot();
        }
    }
    internal static void LaunchPressure(string prefix,string headline,bool combined=false){
        if(prefix.Length is <1 or >32||!prefix.All(c=>char.IsAsciiLetterOrDigit(c)||c is '-' or '_'))return;
        var reason=headline switch {
            "Projected memory exceeds host capacity" or "Limited CPU and memory after launch" or
            "Limited memory after launch" or "High CPU demand after launch"=>headline,
            _=>"Resource pressure likely after launch"
        };
        Volatile.Read(ref current)?.ObserveIncident("WARN",combined?"Resource planning · Multiple profiles":"Resource planning · ["+prefix+"]",
            reason+". Review Performance or start fewer servers. Launch remains available.");
    }
    internal static object[] Incidents()=>Rows("desktop");
    internal static HashSet<int> IncidentRequestIds()=>Rows("desktop").SelectMany(i=>i.timeline)
        .SelectMany(c=>c.request is int id ? c.earlierRequests.Append(id) : c.earlierRequests).ToHashSet();
    internal static object JournalSummary(){
        var rows=Rows("desktop");
        return new {
            schema=1,createdUtc=DateTime.UtcNow,groups=rows.Length,occurrences=rows.Sum(i=>i.count),
            unread=rows.Count(i=>i.unread),open=rows.Count(i=>!i.resolved),
            firstTime=rows.Select(i=>(long?)i.firstTime).Min(),lastTime=rows.Select(i=>(long?)i.time).Max(),
            categories=new {action=rows.Count(i=>i.kind=="action"),restriction=rows.Count(i=>i.kind=="restriction"),
                missing=rows.Count(i=>i.kind=="missing"),complete=rows.Count(i=>i.kind=="complete")},
            levels=new {ERROR=rows.Count(i=>i.level=="ERROR"),WARN=rows.Count(i=>i.level=="WARN"),
                CONTEXT=rows.Count(i=>i.level=="CONTEXT")}
        };
    }
    private static Incident[] Rows(string reader){
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        Incident[] rows;
        lock(trace.notices){
            trace.reads.TryGetValue(ReaderKey(reader),out var marks);
            rows=trace.incidents.Values.Select(i=>i with {unread=marks?.Contains(i.id)!=true}).ToArray();
        }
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
        return trace!=null&&action!="read"&&trace.ChangeFor("desktop",id,action,null,null);
    }
    private readonly Dictionary<string,HashSet<long>> reads=new();
    private static bool ReaderValid(string reader)=>reader is "desktop"||reader is {Length:64}&&reader.All(char.IsAsciiHexDigitUpper);
    private static string ReaderKey(string reader)=>Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(reader)));
    private void InvalidateReads(long id){
        foreach(var marks in reads.Values)marks.Remove(id);
        QueueSnapshot();
    }
    internal static int UnreadCount(string reader){
        var trace=Volatile.Read(ref current);
        if(trace==null||!ReaderValid(reader))return 0;
        var key=ReaderKey(reader);
        lock(trace.notices)return trace.incidents.Count-(trace.reads.TryGetValue(key,out var marks)?marks.Count:0);
    }
    private bool ChangeFor(string reader,long id,string? action,long? expected,Func<bool>? authorized){
        if(id<=0||action is not ("acknowledge" or "resolve" or "reopen" or "read"))return false;
        var key=ReaderKey(reader);
        lock(notices){
            var pair=incidents.FirstOrDefault(p=>p.Value.id==id);
            if(pair.Value==null||expected!=null&&pair.Value.revision!=expected||authorized?.Invoke()==false)return false;
            if(action!="read"){
                if(pair.Value.level=="CONTEXT"||pair.Value.resolved!=(action=="reopen")||
                   action=="acknowledge"&&pair.Value.acknowledged)return false;
                incidents[pair.Key]=pair.Value.Transition(action,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
                if(action=="reopen")InvalidateReads(id);
            }
            if(!reads.TryGetValue(key,out var marks)){
                if(reads.Count>=ReaderLimit)reads.Remove(reads.Keys.First());
                reads[key]=marks=[];
            }
            if(marks.Add(id)||action!="read")QueueSnapshot();
            return true;
        }
    }
    internal static object? NotificationView(string reader,JsonElement? change,bool browser,Func<bool>? authorized=null){
        var trace=Volatile.Read(ref current);
        if(trace==null||!ReaderValid(reader)||browser==(reader=="desktop")||authorized?.Invoke()==false)return null;
        if(change is {} input&&(input.ValueKind!=JsonValueKind.Object||
            !input.TryGetProperty("id",out var key)||key.ValueKind!=JsonValueKind.Number||!key.TryGetInt64(out var id)||
            !input.TryGetProperty("revision",out var rev)||rev.ValueKind!=JsonValueKind.Number||!rev.TryGetInt64(out var revision)||
            !input.TryGetProperty("action",out var action)||action.ValueKind!=JsonValueKind.String||
            !trace.ChangeFor(reader,id,action.GetString(),revision,authorized)))return null;
        var incidents=Rows(reader);
        var unread=incidents.Count(i=>i.unread);
        if(browser)return new {ok=true,events=BrowserNotices(),incidents,unread,notificationState=trace.notificationState};
        return new {writer=Health(),events=Journal(),incidents,unread};
    }
    private readonly Dictionary<(string Level,string Area,string Message),long> recentAlerts=new();
    private readonly Channel<Entry> events=Channel.CreateBounded<Entry>(
        new BoundedChannelOptions(Capacity+1){SingleReader=true,AllowSynchronousContinuations=false});
    private static DesktopTrace? current;
    private long errors,warnings,context,performance,debug;
    private sealed record ProfileDisk(string Prefix,long Started,long Time,string Quality,double? Read,double? Write);
    private volatile ProfileDisk[] profiles=[];
    // The worker sends the same login state on every poll. Retain only its
    // numeric identity and a fixed explanation, never the device link or code.
    private readonly Dictionary<string,(long Started,long Expires,string Message)> loginWarnings=new();
    private readonly Dictionary<string,string> restoredLogins=new();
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
            // The first authoritative poll reconciles an open warning after restart.
            // A repeated poll is not another occurrence or a reason to lose read marks.
            if(restoredLogins.Remove(key,out var restored)){
                if(restored==message){
                    loginWarnings[key]=next;
                    return;
                }
                ClearWarning($"Server Control · Login for [{key}]",restored);
            }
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
    private void ClearWarning(string area,string message,string level="WARN"){
        var request=StripRequest(ref area);
        lock(notices){
            var key=(level,area,message);
            if(incidents.TryGetValue(key,out var prior)&&!prior.resolved&&prior.Request==request){
                incidents[key]=prior.Transition("cleared",DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
                QueueSnapshot();
                // A fresh failure after confirmed recovery merits its own alert.
                recentAlerts.Remove(key);
            }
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
        row["journal.rejectedSpans"]=Interlocked.Read(ref t.rejectedSpans);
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
    private long dropped,droppedErrors,failures,noticeId,rejectedSpans;
    private int regular,pending,closing;
    private volatile string state="Starting";
    internal static volatile bool DebugEnabled=true;
    private readonly Task writer;
    // Keep just the curated incident records and pseudonymous read sets.
    // File-only diagnostics, REC rows and live notices never enter this snapshot.
    private sealed record Snapshot(int version,Incident[] rows,Dictionary<string,long[]> marks);
    private const int SnapshotLimit=2*1024*1024;
    private readonly string notificationPath;
    private readonly string storageRoot;
    private volatile string notificationState="Ready";
    private readonly Channel<bool> dirty=Channel.CreateBounded<bool>(new BoundedChannelOptions(1){
        SingleReader=true,FullMode=BoundedChannelFullMode.DropWrite,AllowSynchronousContinuations=false});
    private readonly Task saver;
    private void QueueSnapshot(){
        if(notificationState!="Unavailable")dirty.Writer.TryWrite(true);
    }
    // Standalone fixtures also compile this source without a ProtectedData package.
    private static class SnapshotProtection {
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        private struct Blob { public int size; public IntPtr data; }
        [System.Runtime.InteropServices.DllImport("crypt32.dll",ExactSpelling=true)]
        private static extern bool CryptProtectData(ref Blob input,IntPtr description,IntPtr entropy,
            IntPtr reserved,IntPtr prompt,int flags,out Blob output);
        [System.Runtime.InteropServices.DllImport("crypt32.dll",ExactSpelling=true)]
        private static extern bool CryptUnprotectData(ref Blob input,IntPtr description,IntPtr entropy,
            IntPtr reserved,IntPtr prompt,int flags,out Blob output);
        [System.Runtime.InteropServices.DllImport("kernel32.dll",ExactSpelling=true)]
        private static extern IntPtr LocalFree(IntPtr data);
        internal static byte[] Transform(byte[] bytes,bool protect){
            if(bytes.Length is <=0 or >SnapshotLimit)throw new InvalidDataException();
            var handle=System.Runtime.InteropServices.GCHandle.Alloc(bytes,System.Runtime.InteropServices.GCHandleType.Pinned);
            Blob output=default;
            try{
                var input=new Blob{size=bytes.Length,data=handle.AddrOfPinnedObject()};
                // Current Windows user, no UI. Do not prompt when a moved store cannot be opened.
                bool ok=protect?CryptProtectData(ref input,0,0,0,0,1,out output):
                    CryptUnprotectData(ref input,0,0,0,0,1,out output);
                if(!ok||output.size is <=0 or >SnapshotLimit)throw new InvalidDataException();
                var result=new byte[output.size];
                System.Runtime.InteropServices.Marshal.Copy(output.data,result,0,result.Length);
                return result;
            }finally{
                if(output.data!=IntPtr.Zero)LocalFree(output.data);
                handle.Free();
            }
        }
    }
    private static void GuardJournalPath(string path){
        var absolute=Path.GetFullPath(path);
        if(absolute.StartsWith(@"\\",StringComparison.Ordinal))throw new IOException();
        string part=Path.GetPathRoot(absolute)!;
        foreach(string name in absolute[part.Length..].Split(Path.DirectorySeparatorChar,StringSplitOptions.RemoveEmptyEntries)){
            part=Path.Combine(part,name);
            try{
                if((File.GetAttributes(part)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)throw new IOException();
            }catch(FileNotFoundException){return;}catch(DirectoryNotFoundException){return;}
        }
    }
    private void LoadSnapshot(){
        try{
            GuardJournalPath(notificationPath);
            using var stream=new FileStream(notificationPath,FileMode.Open,FileAccess.Read,FileShare.Read);
            if(stream.Length is <=0 or >SnapshotLimit)throw new InvalidDataException();
            var bytes=new byte[(int)stream.Length];
            stream.ReadExactly(bytes);
            var saved=JsonSerializer.Deserialize<Snapshot>(SnapshotProtection.Transform(bytes,false));
            if(saved is not {version:1,rows.Length:<=IncidentLimit,marks.Count:<=ReaderLimit})throw new InvalidDataException();
            static bool Text(string s)=>s is {Length:>0 and <=1024}&&!s.Any(char.IsControl)&&!Sensitive(s);
            var ids=new HashSet<long>();
            foreach(var row in saved.rows){
                if(row.id is <=0 or >9007199254740991L||!ids.Add(row.id)||row.count<=0||
                    row.level is not ("ERROR" or "WARN" or "CONTEXT")||row.area.Length>128||
                    !row.area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c))||
                    row.profile.Length>32||!row.profile.All(c=>char.IsAsciiLetterOrDigit(c)||c is '_' or '-')||
                    !Text(row.detail)||row.timeline.Length is 0 or >HistoryLimit||
                    row.timeline.Any(c=>c.level!=row.level||!Text(c.detail)||c.earlierRequests is null or {Length:>=HistoryLimit}||
                        c.earlierRequests.Any(n=>n<=0||n==c.request)||c.earlierRequests.Distinct().Count()!=c.earlierRequests.Length)||row.history.Length>HistoryLimit||
                    row.history.Any(h=>h.action is not ("acknowledge" or "resolve" or "reopen" or "cleared")))
                    throw new InvalidDataException();
                incidents.Add((row.level,row.area,row.detail),row with {revision=NextRevision()});
                if(row.level=="WARN"&&!row.resolved&&row.area==$"Server Control · Login for [{row.profile}]"&&
                    row.detail.StartsWith("Hytale server ",StringComparison.Ordinal))restoredLogins[row.profile]=row.detail;
                incidentId=Math.Max(incidentId,row.id);
            }
            foreach(var (key,marks) in saved.marks){
                if(key.Length!=64||!key.All(char.IsAsciiHexDigitUpper)||marks.Length>IncidentLimit||marks.Any(id=>!ids.Contains(id)))
                    throw new InvalidDataException();
                reads.Add(key,marks.ToHashSet());
            }
        }catch(FileNotFoundException){}catch(DirectoryNotFoundException){}
        catch(Exception){
            // Preserve an unreadable or foreign snapshot. Never silently overwrite it.
            reads.Clear();incidents.Clear();restoredLogins.Clear();incidentId=0;notificationState="Unavailable";
        }
    }
    private void SaveSnapshot(){
        StorageInventory.CheckOwnership(storageRoot);
        Snapshot snapshot;
        lock(notices)snapshot=new(1,incidents.Values.ToArray(),reads.ToDictionary(p=>p.Key,p=>p.Value.ToArray()));
        var bytes=SnapshotProtection.Transform(JsonSerializer.SerializeToUtf8Bytes(snapshot),true);
        GuardJournalPath(notificationPath);
        Directory.CreateDirectory(Path.GetDirectoryName(notificationPath)!);
        GuardJournalPath(notificationPath);
        string temporary=notificationPath+"."+Guid.NewGuid().ToString("N")+".tmp";
        bool created=false;
        try{
            using(var output=new FileStream(temporary,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                created=true;
                output.Write(bytes);
                output.Flush(true);
            }
            GuardJournalPath(notificationPath);
            StorageInventory.CheckOwnership(storageRoot);
            GuardJournalPath(temporary);
            File.Move(temporary,notificationPath,true);
            created=false;
        }finally{if(created){StorageInventory.CheckOwnership(storageRoot);GuardJournalPath(temporary);File.Delete(temporary);}}
    }
    private async Task SaveLoop(){
        // The main writer already reports storage outages. Never feed a second
        // diagnosis for the same blocked directory back into its emergency reserve.
        bool CanReport()=>state=="Healthy"&&Volatile.Read(ref closing)==0&&Volatile.Read(ref regular)<RegularLimit;
        bool retry=false;
        long saveId=0;
        while(retry||await dirty.Reader.WaitToReadAsync()){
            var started=Stopwatch.StartNew();
            var area="Notification storage · request "+(++saveId);
            if(DebugEnabled&&!retry&&CanReport())
                Enqueue("DEBUG",area,"Collecting notification changes for one protected write.",null,fileOnly:true);
            if(Volatile.Read(ref closing)==0)await Task.Delay(retry?1000:200);
            dirty.Reader.TryRead(out _);
            try{
                SaveSnapshot();
                if((retry||notificationState=="Ready")&&CanReport())
                    Enqueue("CONTEXT",area,"Notification history and personal read marks were saved for the next session.",null,fileOnly:true);
                notificationState="Saved";
                retry=false;
            }catch(Exception){
                if(!retry&&CanReport())Enqueue("ERROR",area,"Could not save notification history. Current changes are in memory. Check disk space and access.",null,fileOnly:true);
                notificationState="Retrying";
                retry=Volatile.Read(ref closing)==0;
            }
            if(CanReport())
                Enqueue("PERF",area,"Saving notification history including coalescing wait",started.Elapsed.TotalMilliseconds,fileOnly:true);
        }
    }
    private readonly SemaphoreSlim closingSignal=new(0,1);
    private static long pollCount,lines,slowest,lastReport=Environment.TickCount64;
    public DesktopTrace(string root,bool smoke)
    {
        storageRoot=Path.GetFullPath(root);
        notificationPath=Path.Combine(storageRoot,"Logs","Desktop","Notifications.dat");
        LoadSnapshot();
        Volatile.Write(ref current,this);
        writer=Task.Run(()=>WriteLoop(Path.Combine(storageRoot,"Logs","Desktop")));
        saver=Task.Run(SaveLoop);
        if(notificationState=="Unavailable")
            Enqueue("ERROR","Notifications","Previous notification history could not be opened. Changes are in memory only. Check the original Windows account and journal folder.",null,fileOnly:true);
        Log("CONTEXT","Startup",smoke?"Started isolated desktop checks.":"Opening the desktop workspace.");
    }

    internal static object Health()
    {
        var trace=Volatile.Read(ref current);
        string state=trace?.state??"Stopped";
        int queued=trace==null?0:Volatile.Read(ref trace.pending);
        long oldest=trace==null?0:Interlocked.Read(ref trace.oldestPending);
        long flushed=trace==null?0:Interlocked.Read(ref trace.lastFlush);
        return new {state,notificationState=trace?.notificationState??"Stopped",
            droppedByLevel=trace?.fileLoss.Snapshot(),skippedByLevel=trace?.captureLoss.Snapshot(),
            oldestPendingMs=queued==0||oldest==0?0:Math.Max(0,Environment.TickCount64-oldest),
            lastFlushUnixMs=flushed==0?(long?)null:flushed,
            finalFlush=trace==null?"Unavailable":state=="Stopped"?(queued==0?"Flushed":"Unconfirmed"):
                Volatile.Read(ref trace.closing)!=0?"Draining":"Open",
            skipped=trace==null?0:Interlocked.Read(ref trace.skipped),
            rejectedSpans=trace==null?0:Interlocked.Read(ref trace.rejectedSpans),
            dropped=trace==null?0:Interlocked.Read(ref trace.dropped),
            droppedErrors=trace==null?0:Interlocked.Read(ref trace.droppedErrors),
            failures=trace==null?0:Interlocked.Read(ref trace.failures),
            pending=queued,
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

    // Only the same curated notices used by desktop Live Logs. Never export the file writer queue.
    internal static object[] BrowserNotices()
    {
        var trace=Volatile.Read(ref current);
        if(trace==null)return [];
        Notice[] recent;
        lock(trace.notices)recent=trace.notices.ToArray();
        return recent.Select(n=>new {
            id="notice-"+n.id,source="Program",level=n.level,stamp=n.time,
            time=DateTimeOffset.FromUnixTimeMilliseconds(n.time).LocalDateTime.ToString("yyyy-MM-dd HH:mm:ss"),
            text=Sensitive(n.area)||Sensitive(n.detail)?"Sensitive diagnostic data withheld.":
                n.area+" · "+n.detail+(n.ms is double ms?$" · {ms} ms":"")
        }).ToArray<object>();
    }

    private void Notify(string level,string detail,string area="Diagnostics",bool coalesce=false,int? correlation=null)
    {
        lock(notices){
            // UI request numbers are scoped to a route. Never merge separate
            // manual attempts just because they have the same explanation.
            string route=area;
            bool linked=coalesce && StripRequest(ref route) is >0;
            var key=(level,area,detail);
            long now=Environment.TickCount64;
            bool repeated=coalesce && recentAlerts.TryGetValue(key,out var previous)&&now-previous<120000;
            // The same refusal may reach us from both the worker and its
            // caller. The private trace retains both source locations.
            if(linked && repeated)return;
            // Another caller may have updated the same incident since our
            // first cause. Check this request's own bounded in-session history.
            bool sameAction=linked&&recentAlerts.Any(p=>p.Key.Level==level&&p.Key.Area==area&&now-p.Value<120000);
            ObserveIncident(level,area,area=="Diagnostics"&&detail.StartsWith("Queue full.",StringComparison.Ordinal)
                ?"Journal capacity was reached. Review dropped entries and check available disk space.":detail,correlation,sameAction);
            if(coalesce){
                // Keep independent background occurrences in Journal and REC.
                if(repeated){Remember(level,area,detail,historyOnly:true);return;}
                if(recentAlerts.Count>=128)recentAlerts.Remove(recentAlerts.MinBy(p=>p.Value).Key);
                recentAlerts[key]=now;
                if(sameAction){Remember("CONTEXT",area,detail,historyOnly:true);return;}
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
    // A worker can read private files and external text. Only translate fixed codes
    // here. The caller never gets to supply arbitrary prose to the public journal.
    private static string? ProfileReason(string code)
    {
        if(code=="profile_spt_http_invalid")
            return "SPT could not verify http.json. Check JSON syntax, the bind address and the API port (1–65535), then run Verify again.";
        if(code=="profile_java_auto_missing")
            return "ECC found no usable java.exe on PATH or under JAVA_HOME. Install compatible Java or select java.exe in Launcher. Restart ECC after changing the environment, then run Verify.";
        if(code=="profile_java_review_missing")
            return "ECC found a Java candidate outside PATH and JAVA_HOME. Review it and select a trusted java.exe in Launcher, then run Verify.";
        if(code=="profile_java_missing")
            return "ECC could not find the selected Java executable. Correct java.exe in Launcher or clear the selection to use PATH or JAVA_HOME, then run Verify.";
        if (!code.StartsWith("profile_", StringComparison.Ordinal)) return null;
        var split = code.LastIndexOf('_');
        if (split <= 8) return null;
        if(code[8..split]=="join_config"){
            var problem=code[(split+1)..] switch {
                "unsafe"=>"ECC refused the selected path. Select a local file without links.",
                "missing"=>"The file is missing. Check the selected server folder.",
                "denied"=>"Windows denied access. Check the ECC account's read permission.",
                "unreadable"=>"ECC could not read the file. Check file locks and drive access.",
                "invalid"=>"The format is invalid. Check JSON syntax, the bind address and the configured port.",
                _=>null
            };
            return problem==null?null:"Join could not verify the connection settings file (http.json for SPT). "+problem+" Retry Join after correcting it.";
        }
        var target = code[8..split] switch
        {
            "folder" => "dedicated server folder",
            "launcher" => "startup file selected under Launcher",
            "java" => "Java executable selected under Launcher",
            "logs" => "game log selected under Logs",
            "config" => "active configuration file",
            _ => null
        };
        if (target == null) return null;
        return code[(split + 1)..] switch
        {
            "unsafe" => $"ECC refused the {target} during local validation. Choose a local, unlinked path for this installation in Server Manager and run Verify again.",
            "missing" => $"ECC could not find the {target}. Check the selected installation in Server Manager and whether first launch must generate this file. Run Verify after correcting the path.",
            "denied" => $"Windows denied access to the {target}. Check read access for the account running ECC, then run Verify again.",
            "unreadable" => $"ECC could not read the {target}. Check whether the drive is available or another program has locked the file. Recheck the selection in Server Manager and run Verify.",
            "invalid" => $"The {target} failed its format check. Review the file in Config Editor and compare it with the last working revision before running Verify again.",
            _ => null
        };
    }

    // Preparation runs before ECC closes. Only compare fixed exception messages.
    // File and verification errors can carry private paths in their message.
    internal static string UpdateRefusal(Exception error,bool rollback) => error switch {
        InvalidOperationException {Message:"Use a packaged copy of ECC for updates."} => "update.package",
        InvalidOperationException {Message:"A recovery transaction is pending."} => "update.pending",
        InvalidOperationException {Message:"A fixed drive is required."} => "update.drive",
        InvalidOperationException {Message:"Choose a newer version of ECC."} => "update.version",
        IOException {Message:"Insufficient backup space."} => "update.capacity",
        IOException {Message:"Linked application entry." or "Linked update paths are not supported."} => "update.link",
        UnauthorizedAccessException => "update.denied",
        DirectoryNotFoundException or FileNotFoundException => "update.missing",
        InvalidDataException when rollback => "update.rollback",
        InvalidDataException or System.Security.Cryptography.CryptographicException => "update.verify",
        IOException => "update.io",
        _ => "update.review"
    };

    // Codes describe the last confirmed boundary. After dispatch ECC cannot
    // assume the game ignored a request merely because its reply went missing.
    private static string? Explain(string code)
    {
        const string uncertain = " Delivery is unknown. Check the game process and its latest log before repeating this action.";
        return code switch
        {
            "update.package" => "ECC requires a packaged copy with a valid version, Start ECC Preview.exe and Tools/EccUpdateWorker.ps1. Open the packaged app outside the development folder and check Updates again.",
            "update.pending" => "Backups/EccUpdates/Pending.txt indicates an unfinished update. Keep the backup intact. Check update history, close ECC and review Tools/Recover-EccUpdate.ps1 before another install.",
            "update.drive" => "The update requires a fixed local drive for replacement and recovery. Close ECC and move the complete portable folder to a fixed drive before updating.",
            "update.version" => "The selected release is not newer than the installed version. Open Updates and check for a newer release on the selected channel.",
            "update.capacity" => "Free space on the ECC drive is below the calculated backup and extraction requirement. Keep recovery files intact, free space on this drive and repeat the update check.",
            "update.link" => "A linked folder or file prevents a self-contained backup. Check the ECC and update folders for symbolic links or junctions. Use a complete independent copy for this update.",
            "update.denied" => "Windows denied file access during update preparation. Check read and write permissions on the portable folder, Backups and Requirements/Updates before retrying.",
            "update.missing" => "A required folder or update file was missing during preparation. Check the packaged installation and the selected ZIP, JSON and signature files before retrying.",
            "update.rollback" => "The recorded rollback version could not be confirmed. Keep the backup intact and refresh Updates to review the available recovery point.",
            "update.verify" => "ECC could not verify the package contents or release identity. Recheck the channel and download the matching ZIP, JSON and signature together from the approved release.",
            "update.io" => "A file operation failed while preparing the update. Check the drive, available space and locks on the application and update folders. Review Updates before another attempt.",
            "update.review" => "Update preparation ended before ECC could verify all prerequisites. Review the selected version, package and backup location in Updates before another attempt.",
            "update.handoff" => "Preparation passed but ECC lost confirmation during shutdown or handoff. Check update history and the installed version before starting another installation.",
            "tool.curseKey" => "ECC found no usable CurseForge API key before contacting the catalog. On the server PC, open Settings > CurseForge, save the key and refresh Discover.",
            "tool.version" => "The Hytale downloader returned no recognizable server version. Update the downloader in Hytale Manager, then check the server version again.",
            "tool.network" => "The Hytale downloader reported a network failure. Check host connectivity and system time, then refresh the server version in Hytale Manager.",
            "tool.storage" => "The Hytale downloader reported a storage failure. Check free space and write permissions under ECC Requirements, then retry the downloader check.",
            "tool.login" => "The Hytale downloader rejected its saved login. Renew downloader authorization in Hytale Manager and check the server version again. The game's separate login does not authorize downloads.",
            "tool.exit" => "The Hytale downloader stopped without a confirmed result. Check its installed version, saved login and connectivity in Hytale Manager before another download.",
            "tool.modAuth" => "The mod provider rejected authentication. No new files were installed. Check the configured provider key before retrying.",
            "tool.modDenied" => "Mod access was denied. No new files were installed. Check provider permissions and the Windows account running ECC before retrying.",
            "tool.modRate" => "The mod provider limited requests. No new files were installed. Wait before retrying the lookup.",
            "tool.modTimeout" => "The mod provider did not respond in time. No new files were installed. Check the connection and retry the lookup.",
            "tool.modUnavailable" => "ECC could not read the mod provider response. No new files were installed. Check service availability and retry the lookup.",
            "tool.modTransfer" => "The mod transfer failed. No new files were installed. Check the connection and free space in ECC before retrying.",
            "tool.modIntegrity" => "The mod download did not match its approved size, checksum or source. No new files were installed. Refresh the published release and review it again before retrying.",
            "tool.timeout" => "The Hytale downloader timed out waiting for a result. Check the current login and installed files in Hytale Manager before requesting fresh authorization.",
            "tool.spawn" => "Windows could not launch the Hytale downloader. Check its selected executable and run permissions in Hytale Manager before retrying.",
            "tool.cleanup" => "Hytale mod replacement finished, but cleanup failed. Keep the recovery files, refresh Installed and verify the active version before any further changes.",
            "server.spawn" => "ECC could not start the PowerShell server worker. Check the desktop package for ServerBridge.ps1 and permission to start Windows PowerShell. No game command was sent.",
            "server.pipe" => "Windows could not open ECC's private worker channel. Check local process permissions and restart ECC after checking for running games. No game command was sent.",
            "server.connectTimeout" => "The server worker did not connect to ECC within 15 seconds. Check Windows PowerShell startup and package access. No game command was sent.",
            "server.bootstrap" => "The PowerShell worker exited before opening the private connection. Verify ServerBridge.ps1 and its modules in the installed copy. No game command was sent.",
            "server.exit" => "The server worker exited before ECC confirmed the result. Restart ECC only after checking game ownership." + uncertain,
            "server.disconnected" => "The worker reply channel closed before a complete response arrived." + uncertain,
            "server.timeout" => "The server worker did not answer within the request deadline. A save or backup may still be running." + uncertain,
            "server.invalid" => "ECC could not validate the worker reply or recover a matching status. Verify process ownership in Server Control." + uncertain,
            "server.delivery" => "Writing to the server worker was interrupted before ECC could confirm delivery." + uncertain,
            "server.response" => "ECC could not process the server response. Check the worker and desktop package versions." + uncertain,
            "profile_changed" => "The selected profile changed during the check. Refresh Profiles and select the current revision before trying again.",
            "profile_busy" => "The profile reader is busy. ECC could not confirm this request. Wait for the current profile operation to finish, then retry the check.",
            "profile_timeout" => "The profile worker did not answer before the deadline. The displayed connection or health data may be stale. Recheck the profile folder and retry the lookup.",
            "profile_unavailable" => "The profile reader did not return usable data. Check that the profile still exists and that ECC can read its folder. Refresh Profiles before retrying.",
            "profile.ram" => "Minimum RAM exceeds maximum RAM. Open Profile Editor, set the minimum at or below the maximum and save the draft again.",
            "profile.restart" => "The warning period reaches or exceeds the restart interval. Shorten the warning in Profile Editor before saving.",
            "profile.name" => "The proposed profile name is invalid or already in use. Choose a unique name in Profile Editor and save again.",
            "profile.launcher" => "The profile requires a dedicated server launch file. Open Launcher and select the installed server executable or script.",
            "profile.review" => "The profile worker did not confirm this operation. Check the field message in Profile Editor and refresh Profiles to verify the saved revision before resubmitting.",
            "config.stale" => "The file changed on disk after the editor opened it. ECC refused to overwrite the newer revision. Keep a copy of your draft, reload the file and compare your edits.",
            "config.shared" => "Another running or recovering server shares this file. Stop all servers using it and finish recovery before restoring the configuration.",
            "config.syntax" => "The draft failed JSON or XML validation. Inspect brackets, quotes and closing tags in Raw and validate again before saving.",
            "config.size" => "The file exceeds the 1 MiB editor limit. Preserve the original and check the selected file and size before editing outside ECC.",
            "config.missing" => "The editor could not find the selected local configuration. Check Config Root in Server Manager and whether the server must first generate its files, then refresh the config list.",
            "config.denied" => "Windows denied configuration file access. Verify folder permissions for the account running ECC and reload the selected file before another write.",
            "config.encoded" => "The edited text contains characters the original encoding cannot store. Remove or replace those characters before saving.",
            "config.saved" => "The file was saved but the editor could not rebuild the view. Reload the saved revision before making another change.",
            "config.recovery" => "ECC could not validate the selected recovery copy. Keep the current file, reopen History and preview another verified copy before restoring.",
            "config.review" => "The configuration worker did not confirm this action. Check the editor's field message, reload the file and compare its revision with History before retrying.",
            "config.setup" => "The configuration worker could not load its dependencies. Check ConfigDocuments.psm1 and the packaged profile types, then reopen Config Editor.",
            "settings.path" => "ECC expected a regular file at Config/Settings.json but found a folder or link. Preserve it and restore a regular settings file in Config before reopening Settings.",
            "settings.tooLarge" => "Config/Settings.json exceeds the 2 MiB reader limit. Back up the file, check for oversized or duplicated sections and reopen Settings.",
            "settings.conflict" => "Settings changed after this page opened. ECC rejected the stale draft before writing. Reload Settings, compare the current values and reapply your edits.",
            "settings.race" => "Settings changed while ECC prepared the save. ECC stopped before replacing the file. Reload Settings and compare your draft with the latest values.",
            "settings.readRace" => "Settings changed during the final read. The displayed revision cannot be trusted. Reopen Settings and compare the saved values before another write.",
            "settings.json" => "Config/Settings.json could not be parsed as a JSON object. Back up the file, check its syntax or restore a known working copy, then reopen Settings.",
            "settings.palette" => "DesktopThemes in Config/Settings.json is not a settings object. ECC left the palette unchanged. Check the last working revision before saving again.",
            "settings.interval" => "Scheduled restarts need a positive interval. Set the restart interval in Server defaults or turn off scheduled restarts before saving.",
            "settings.busy" => "Another ECC session held the settings lock for five seconds. This request did not write the file. Wait for the other save and reload Settings.",
            "settings.invalid" => "ECC rejected an unsupported setting or value before saving. Check the selected options and numeric limits in Settings, then resubmit.",
            "settings.write" => "The settings store did not confirm the replacement of Config/Settings.json. Check free space and write access, then reload the file before another save.",
            "settings.readback" => "The settings store reported a save, but the values read back differed. Reload Settings and compare the saved revision before reapplying any changes.",
            "settings.denied" => "Windows denied access while processing settings. Check the ECC account's permissions on Config and Settings.json. Reload to confirm the saved revision.",
            "settings.io" => "Windows could not read Config/Settings.json. Check whether the drive is available and another process has locked the file. Reload before assuming a save failed.",
            "settings.spawn" => "ECC could not start Windows PowerShell to open SettingsBridge.ps1. Check the local package and permission to run the worker. This request did not write settings.",
            "settings.timeout" => "The settings worker missed its 30-second deadline. A write may have reached disk. Reopen Settings and compare the saved values before retrying.",
            "settings.exit" => "The settings worker exited without confirming the result. Verify SettingsBridge.ps1 and its dependencies, then reopen Settings to check what was saved.",
            "settings.response" => "ECC received an unreadable settings reply. Verify the host and SettingsBridge.ps1 came from the same package. Reload Settings before repeating a save.",
            "settings.unknown" => "The settings worker returned no recognized failure reason. Reopen Settings and compare the on-disk revision before repeating a save. Check the worker stage in Journal.",
            _ => ProfileReason(code)
        };
    }

    internal static string FailureMessage(string code) => Explain(code) ??
        "ECC received an unrecognized diagnostic code. Check the installed host and worker versions. Verify the affected state before repeating the action.";

    // Keep the error itself as the only operator alert. Debug, explanation and
    // timing travel through the existing bounded writer and REC queues.
    internal static string Failure(string area, string code, double? elapsed = null) =>
        ReportFailure(area,code,elapsed,null);

    // Preserve numeric evidence without copying PowerShell output or JSON fragments.
    internal static string TransportFailure(string area,string code,double elapsed,int? exitCode,JsonException? parser=null) =>
        ReportFailure(area,code,elapsed,null,exitCode,parser);

    private static string ReportFailure(string area,string code,double? elapsed,JsonElement? worker,
        int? exitCode=null,JsonException? parser=null)
    {
        var message = Explain(code);
        if (message == null) { code = "unknown"; message = FailureMessage(code); }
        if(exitCode.HasValue)message+=" Worker exit code "+exitCode.Value+".";
        if(parser is {LineNumber:long line,BytePositionInLine:long offset})
            message+=$" The worker reply failed JSON parsing at line {line+1}, byte offset {offset}.";
        if(worker is JsonElement tool && code.StartsWith("tool.",StringComparison.Ordinal) &&
            tool.TryGetProperty("toolExit",out var exit) && exit.ValueKind==JsonValueKind.Number && exit.TryGetInt32(out var number))
            message+=" Downloader exit code "+number+".";
        // A field is useful for recovery, but even a property name may come from
        // arbitrary caller input. Never include its value, revision or account ID.
        if(worker is JsonElement data && code.StartsWith("settings.",StringComparison.Ordinal)){
            if(data.TryGetProperty("field",out var field) && field.ValueKind==JsonValueKind.String){
                var guide=field.GetString() switch {
                    "PollIntervalSeconds"=>"PollIntervalSeconds must be a positive whole number of seconds.",
                    "AutoSaveIntervalMinutes"=>"AutoSaveIntervalMinutes must be a positive whole number of minutes.",
                    "ScheduledRestartHours"=>"Check ScheduledRestartHours. A zero interval requires scheduled restarts to be off.",
                    "ScheduledRestartEnabled"=>"ScheduledRestartEnabled must be true or false.",
                    "AutoSaveEnabled"=>"AutoSaveEnabled must be true or false.",
                    "DesktopProcessPriority"=>"Select a process priority from the Server defaults list.",
                    "Theme"=>"Select an available theme in Appearance.",
                    "DesktopStartup"=>"Choose an available startup page in General and startup.",
                    _=>null
                };
                if(guide!=null)message+=" "+guide;
            }
            if(data.TryGetProperty("stage",out var stage) && stage.ValueKind==JsonValueKind.String){
                var boundary=stage.GetString() switch {
                    "setup"=>"Worker setup failed before settings were processed.",
                    "lock"=>"ECC was waiting for exclusive settings access.",
                    "read"=>"ECC was reading the stored revision. No save was attempted.",
                    "validate"=>"ECC was validating the draft. The saved file was left intact.",
                    "write"=>"ECC reached the replacement step. The disk result is unknown.",
                    "readback"=>"The store reported a write. ECC could not verify the resulting file.",
                    _=>null
                };
                if(boundary!=null)message=boundary+" "+message;
            }
        }
        var trace = Volatile.Read(ref current);
        if (trace == null) return message;
        Known("DEBUG", area, "Request stopped at " + code + ". Inspect the preceding worker steps for this request.");
        Known("CONTEXT", area, code.StartsWith("tool.",StringComparison.Ordinal)
            ? "ECC stopped the tool request. Check the reported stage before repeating it. ECC will not repeat the operation automatically."
            : code=="update.handoff"
            ? "The install outcome is unknown. ECC will not repeat the handoff."
            : code.StartsWith("update.",StringComparison.Ordinal)
            ? "ECC stopped before handing control to the installer. Installed application files were not replaced."
            : code is "server.spawn" or "server.pipe" or "server.connectTimeout" or "server.bootstrap"
            ? "ECC stopped before dispatch because the local worker could not establish its private channel."
            : code.StartsWith("server.", StringComparison.Ordinal)
            ? "ECC cannot confirm the server action. It will not replay the command or infer that the game stopped."
            : code.StartsWith("config.",StringComparison.Ordinal)
            ? "ECC checked the selected configuration against the saved profile. It will not repeat the file operation automatically."
            : code.StartsWith("profile.",StringComparison.Ordinal)
            ? "ECC checked the proposed profile changes against the saved library. Review the recorded result before editing again."
            : code.StartsWith("profile_", StringComparison.Ordinal)
                ? "ECC could not verify the selected profile resource. Confirm it before relying on connection or health information."
                : "ECC could not confirm the requested settings revision. It will not repeat the request automatically.");
        trace.Enqueue("ERROR", area, message, elapsed, diagnosis:true);
        if (elapsed is double ms && double.IsFinite(ms) && ms >= 0)
            Known("PERF", area, "Elapsed time to " + code + " including any wait before this failure", ms);
        return message;
    }

    // Keep compatibility with fixed English refusals as workers adopt reason codes.
    private static string SettingsReason(JsonElement reply)
    {
        if (reply.TryGetProperty("reason", out var reason) && reason.ValueKind == JsonValueKind.String &&
            reason.GetString() is {Length: <= 64} code && code.StartsWith("settings.", StringComparison.Ordinal) &&
            Explain(code) != null) return code;
        string? text = reply.TryGetProperty("error", out var e) && e.ValueKind == JsonValueKind.String ? e.GetString() : null;
        return text switch
        {
            "Settings file is too large. Check Config before continuing." => "settings.tooLarge",
            "Settings changed since this page opened. Reload settings and reapply your changes." => "settings.conflict",
            "The file changed while preparing this update. Reload settings." => "settings.race",
            "Settings changed during the read. Reload settings." => "settings.readRace",
            "Settings must be a JSON object. Check Config before continuing." => "settings.json",
            "Check DesktopThemes in Config/Settings.json before saving a palette." => "settings.palette",
            "Set a positive ScheduledRestartHours value in Config/Settings.json or disable scheduled restarts." or
            "Choose a restart interval greater than zero before enabling scheduled restarts." => "settings.interval",
            "Another desktop is saving. Reload settings before retrying." => "settings.busy",
            "Provide a settings object." or "Check the setting name, selection and numeric limits." or "Unknown settings request." => "settings.invalid",
            "Could not confirm the settings write. Reload before retrying." => "settings.write",
            "Settings readback differed. Reload before retrying." => "settings.readback",
            _ => "settings.unknown"
        };
    }

    // The LAN protocol sends numeric indexes. Keep their order aligned with
    // diagnostics.js. Desktop also uses this list so a URL can never enter a notice.
    internal static readonly string[] FailureAssets="unknown image portrait wallpaper media font lan-session.js agent-tools.css agent-tools.js agents.css agents.js art.js context-menus.css context-menus.js customize.css customize.js dashboard.css dashboard.js desktop.css desktop.js detect.js diagnostics.js discord.css discord.js editors.css editors.js embed-editor.css embed-editor.js header.css header.js history.js icons.js images.js lan-users.css lan-users.js layout.js lifetime.css lifetime.js maintenance.js mod-plan.js mod-view.css mod-view.js operations.css operations.js overview-side.css overview-side.js patch-dialogs.css patch-dialogs.js performance.css performance.js personalize.css planning.css planning.js remote.css remote.js reply-library.css reply-library.js settings-runtime.js settings.css settings.js tools.css tools.js window-layout.js windows.js wizard.css wizard.js browser-preview.js settings-preview.js landscape.svg".Split(' ');
    internal static readonly string[] FailureStages={"resource","load","initialize","execute","reject"};
    private static string InterfaceMessage(string detail)
    {
        var parts=detail.Split(' ',3);
        if(parts.Length!=3 || parts[0] is not ("Desktop" or "Browser") ||
           !FailureAssets.Contains(parts[2]) || !FailureStages.Contains(parts[1]))
            return "The interface report had no recognized source. Check the current view and reload the matching ECC package before repeating any action.";
        string source=parts[2]=="unknown"?"an unidentified interface component":parts[2];
        string where=parts[0]=="Browser"?"The LAN browser":"The desktop";
        return parts[1] switch {
            "load" => $"{where} could not load {source}. Its controls may be missing. Verify the Desktop/Web files on the host and reload the view.",
            "initialize" => $"{where} began loading {source} but initialization did not finish. Check the installed version and reload ECC before using its controls.",
            "resource" when parts[2].EndsWith(".css",StringComparison.Ordinal) =>
                $"{where} could not load {source}. Controls may be misplaced. Verify this stylesheet under Desktop/Web and reopen the page.",
            "resource" => $"{where} could not display {source}. Check the selected artwork or installed resources and reopen the view. This is a display fault, not a server status.",
            "execute" => $"{where} encountered an error running {source}. Check the affected view and the last host response before repeating a command.",
            _ => $"{where} did not handle the result of an asynchronous action. Its source was unavailable. Check the most recent request in Journal before attempting the action again."
        };
    }

    // The LAN endpoint validates numeric codes and authorization before calling
    // this method. Never promote a URL, stack, username or chat to a notice.
    internal static void BrowserFailure(long page,int request,string action,string reason,string stage,string asset,int elapsed){
        if(page<=0||request<=0||!FailureStages.Contains(stage)||!FailureAssets.Contains(asset))return;
        string operation=action switch {
            "startup" or "click" or "change" or "submit" or "start" or "stop" or "restart" or "startAll" or
            "stopAll" or "addProfile" or "serverAuth" or "openJournal" or "copy" or "clear" or "collapse" or
            "send" or "updateBadge" or "confirm" or "connect" or "openEcc" or "save" or "cancel" or "apply" or "refresh"=>action,
            _=>"unknown"
        };
        string cause=reason switch {
            "resource" or "load" or "initialize" or "execute" or "reject" or "TypeError" or "ReferenceError" or
            "SyntaxError" or "RangeError" or "Error" or "deliveryUnknown" or "refreshFailed"=>reason,
            _=>"unknown"
        };
        var area=Context($"LAN console · web-{page} · {operation}",request,default);
        var guidance=cause switch {
            "deliveryUnknown"=>"The browser lost the reply. ECC did not resend the command. Check Server Control and the latest game log before trying again.",
            "refreshFailed"=>"The browser received a response but could not refresh the server list. Reopen Dashboard and verify the latest status before repeating the command.",
            _=>InterfaceMessage("Browser "+stage+" "+asset)
        };
        Known("DEBUG",area,$"Authenticated browser sample reported {cause} during {stage} in {asset}.");
        Known("CONTEXT",area,"The browser reported a problem with this view. The report itself does not run a game command.");
        Volatile.Read(ref current)?.Enqueue("ERROR",area,cause+" · "+guidance,null,diagnosis:true);
        Known("PERF",area,"Browser sampling window containing the incident, excluding network delivery",elapsed);
    }

    // One failed polling cycle is one observation. Update the open incident
    // on subsequent cycles without generating an alert every three seconds.
    // The collector owns the last failure key and clears it only on real data.
    internal static string SampleFailure(bool ai,Exception error,double ms,string? prior){
        string area=ai?"Performance · AI sampling":"Performance · Host sampling";
        string cause=error switch {
            OperationCanceledException or TimeoutException=>"The sample exceeded its deadline.",
            UnauthorizedAccessException=>"Windows denied access to the sampled resource.",
            JsonException or InvalidDataException=>"The collector returned an unreadable sample.",
            IOException=>"The collector lost access to a local resource.",
            _=>"The sampling worker stopped before returning its readings."
        };
        string detail=cause+(ai
            ?" Open Performance > AI Metrics and check the configured local provider. The last check returned no confirmed readings."
            :" Open Performance > Sensors and check collector status and permissions. A missing reading is unknown, not zero.");
        var trace=Volatile.Read(ref current);
        if(trace==null)return detail;
        if(prior!=null&&prior!=detail)trace.ClearWarning(area,prior,"ERROR");
        Known("DEBUG",area,"Failed while collecting a sample. "+cause);
        Known("CONTEXT",area,"The sampler will try again after three seconds. No server action is required.");
        if(prior==detail){
            trace.ObserveIncident("ERROR",area,detail);
            trace.Enqueue("ERROR",area,detail,ms,fileOnly:true);
        }else trace.Enqueue("ERROR",area,detail,ms,diagnosis:true);
        Known("PERF",area,"Elapsed time to the failed sample",ms);
        return detail;
    }
    internal static void SampleRecovered(bool ai,string prior){
        string area=ai?"Performance · AI sampling":"Performance · Host sampling";
        Volatile.Read(ref current)?.ClearWarning(area,prior,"ERROR");
        Known("CONTEXT",area,"A subsequent collection completed. Check individual readings for unavailable sensors.");
    }

    // Only host-generated terminal outcomes belong in Activity with recording off.
    // The agent identifier here is a non-authorizing audit ID, never an approval.
    private static bool SharedOutcome(string area,string detail){
        if(detail.Length>240||area.Length>160)return false;
        if(area=="Agent delegation")
            return System.Text.RegularExpressions.Regex.IsMatch(detail,
                @"\ADesktopOwner/(hermes|local|codex|chatgpt|claude|grok)/(Assistant|Operator|Autonomous|Administrator) \[[A-Z0-9_-]{1,32}\] (finish Stop|approve Stop|Stop) [a-f0-9]{32} (last-player-out )?(confirmed|failed|stale|revoked|denied|expired)\z");
        if(area=="Operations · Tick"||area.StartsWith("Operations · Run",StringComparison.Ordinal))
            return System.Text.RegularExpressions.Regex.IsMatch(detail,
                @"\AScheduled (Start|Stop|Restart) for \[[A-Z0-9_-]{1,32}\] ended as (Succeeded\. Server Control confirmed the operation\.|Failed\. Server Control could not confirm the action\. Check server status and Live Logs\.)\z");
        if(area.StartsWith("LAN maintenance · ",StringComparison.Ordinal))
            return detail=="Project Zomboid exit confirmed."&&System.Text.RegularExpressions.Regex.IsMatch(area,
                @"\ALAN maintenance · [A-Za-z0-9_.-]{1,48} device [A-Za-z0-9_-]{1,32} · empty \[[A-Z0-9_-]{1,32}\]\z");
        return detail=="Server Control confirmed the bot request."&&System.Text.RegularExpressions.Regex.IsMatch(area,
            @"\ADiscord · (Start|Stop|Restart|Save) \[[A-Z0-9_-]{1,32}\] · request [0-9]+\z");
    }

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
        if(area=="ServerBridge.ps1"&&(detail.StartsWith("DiskTraceSession.cs · Sampler.DiskTraceSession raised ",StringComparison.Ordinal)||
            detail.StartsWith("RollingProfileDiskAccounting.cs · Sampler.RollingProfileDiskAccounting raised ",StringComparison.Ordinal)||
            detail.StartsWith("ContinuousProfileDiskCapture.cs · Sampler.ContinuousProfileDiskCapture raised ",StringComparison.Ordinal)))
            return; // The corresponding Performance sample carries the disk failure category.
        var request=area.LastIndexOf(" · request ",StringComparison.Ordinal);
        var suffix=request>=0 && long.TryParse(area.AsSpan(request+11),out var id)&&id>0?$" · request {id}":"";
        int? correlation=request>=0&&int.TryParse(area.AsSpan(request+11),out var number)?number:null;
        if(request>=0)area=area[..request];
        var safeArea=area.All(c=>char.IsAsciiLetterOrDigit(c)||" ·_[]-.".Contains(c))?area:"Desktop";
        var message=safeArea switch {
            _ when SharedOutcome(safeArea,detail)=>detail,
            _ when safeArea.StartsWith("LAN maintenance · ",StringComparison.Ordinal)&&detail.StartsWith("Shutdown unconfirmed.",StringComparison.Ordinal)=>
                "Shutdown unconfirmed. Check the current launch, roster, session and server logs before retrying.",
            // Only the writer's fixed health messages may enter the recording.
            // Arbitrary exception strings can contain private storage paths.
            "Desktop recording" when detail is
                "Flush failed. Check the recording drive before retrying." or
                "Access denied. Check write permissions for desktop recordings." or
                "Disk full. Free space on the recording drive." or
                "Another recording or archive owns the folder. Retry after it closes." or
                "Low space. Keep 256 MiB free beyond the next sample. Retrying with buffered samples." or
                "Review Recordings and RecordingArchive before retrying."=>detail,
            "Desktop recording" when detail.StartsWith("Stopped with unavailable storage.",StringComparison.Ordinal)=>
                "Recording stopped before all buffered samples could be saved. Check storage and review the lost count in Journal.",
            "Desktop recording" when detail.StartsWith("Recording history",StringComparison.Ordinal)=>
                "Could not read or update recording history. Check folder access and available disk space before retrying.",
            "Desktop recording"=>"The recording writer reported a storage problem. Check free space, folder access and other active recording operations.",
            "Private REC archive" when detail=="Recording lock in use (IOException). No archive created. Originals retained. Retry after recording and other exports finish."=>detail,
            "Private REC archive" when detail.StartsWith("Storage operation stopped (",StringComparison.Ordinal)=>
                "Private archive failed. Originals retained. Check recording access, free space and export folder permissions before retrying.",
            "Desktop diagnostics" when detail=="Stop REC, save settings and wait for other recording operations to finish before retrying the private archive."=>detail,
            "Desktop diagnostics" when detail=="Check recording ownership, local disk space and permissions. Originals are retained."=>detail,
            "Desktop" when detail=="Unhandled UI promise rejection"=>InterfaceMessage("Desktop reject unknown"),
            "Desktop" when detail=="Unhandled UI error"=>InterfaceMessage("Desktop execute unknown"),
            _ when safeArea.StartsWith("Profiles · Verify",StringComparison.Ordinal)&&detail.Contains("LocalPath",StringComparison.Ordinal)=>
                "A path failed local validation. In Profiles, check the server folder, launcher, Java and config paths, then run Verify.",
            _ when safeArea.StartsWith("Profiles · Verify",StringComparison.Ordinal)=>
                "Profile verification reported a problem. Select the profile and review Config health and Requirements before starting.",
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&detail.StartsWith("Relink the ",StringComparison.Ordinal)=>
                "ECC could not read a saved app shortcut for this Windows account. Relink the local application in AI Agents. Other provider settings are still available.",
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&detail.Contains("Grant access to this provider",StringComparison.Ordinal)=>
                "The provider lacks a grant for this profile. Open AI Agents on the host, review the profile and grant access before inspecting it.",
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&safeArea.Contains("InspectRecording",StringComparison.Ordinal)=>
                detail switch {
                    _ when detail.Contains("Close recording or export")=>"Close recording or export and retry from the newest sample. The local recording was locked, changed or could not be read.",
                    _ when detail.Contains("Recording access denied")=>"Recording access denied. Check read permissions on Logs/Desktop/Recordings, then inspect the newest sample.",
                    _ when detail.Contains("Recording unavailable")=>"Recording unavailable. Finish a recording in Settings, then inspect its newest sample.",
                    _ when detail.Contains("Recording data is incomplete")=>"Recording data is incomplete or malformed. Close REC and inspect the newest complete recording.",
                    _=>"Recording inspection did not complete. Check Observer recording access in AI Agents and reopen the newest sample."
                },
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&detail.Contains("Wait for the current request",StringComparison.Ordinal)=>
                "Another AI request is in progress. Wait for it to finish, then refresh AI Agents.",
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&safeArea.EndsWith(" Get",StringComparison.Ordinal)=>
                "ECC could not read AI provider settings. Reopen AI Agents and check the host account's access to saved settings.",
            _ when safeArea.StartsWith("Game tools · Hytale Toggle",StringComparison.Ordinal)&&detail.StartsWith("Mod contents changed after review.",StringComparison.Ordinal)=>
                "Mod contents changed after review. No toggle was sent. Refresh the installed list and review the mod again.",
            _ when safeArea.StartsWith("Game tools · Hytale Toggle",StringComparison.Ordinal)&&detail.StartsWith("This mod changed or moved.",StringComparison.Ordinal)=>
                "This mod changed or moved. Refresh the installed list and check its current state before trying again.",
            _ when safeArea.StartsWith("Game tools",StringComparison.Ordinal)&&detail.Contains("valid CurseForge API key",StringComparison.Ordinal)=>
                "CurseForge requires a valid API key. Save it on the host and refresh the mod list.",
            _ when safeArea.StartsWith("Server monitor",StringComparison.Ordinal)&&detail.Contains("Idle actions paused",StringComparison.Ordinal)=>
                detail.Contains("401",StringComparison.Ordinal)||detail.Contains("403",StringComparison.Ordinal)?
                "Player access denied. Check the server REST credentials and permissions. Idle actions are paused.":
                "Player count unknown. Check server readiness, the player endpoint and connection settings. Idle actions are paused.",
            "Desktop" when detail is "Patch artwork unavailable. Check the installed artwork." or "Wallpaper unavailable. Check the installed artwork." or
                "Interface image unavailable. Check the installed artwork."=>detail,
            "Desktop" when detail=="Interface stylesheet unavailable."=>"A stylesheet failed to load. Verify the installed Desktop/Web files and reload ECC.",
            "Desktop" when detail=="UI resource failed to load"=>"An interface asset failed to load. Verify the installed Desktop/Web files and reopen the view.",
            "Game Images"=>"A game preview could not be displayed. Open Settings and repair Game Images.",
            "LAN console" when detail.Contains("integration/providers",StringComparison.Ordinal)=>
                "The browser could not load AI providers. Refresh AI Agents and check the host connection.",
            "LAN console" when detail.StartsWith("Browser device ",StringComparison.Ordinal)&&detail.Contains("errors. Check the affected browser tab",StringComparison.Ordinal)=>
                "A browser reported an interface error. Check its current view before retrying. This does not confirm a failed server operation.",
            "Navigation" when detail=="Navigation animation unavailable. The selected page remains open."=>detail,
            "Appearance" when detail=="Unable to apply the palette preview."=>detail,
            "Performance" when detail=="Performance chart refresh failed"=>"A chart could not refresh. Check the last sample and reopen Performance.",
            "Performance" when detail is
                "Could not draw the current performance chart. Reopen Performance to rebuild its drawing surface. Sampling continues." or
                "Could not prepare the selected performance history. Check the latest reading and reopen Performance to retry." or
                "Missing performance sample time. Skipped this reading and kept the previous history. Check the sampler if the graph stops updating."=>detail,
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
            "Performance" when detail.EndsWith(" / Trace events lost",StringComparison.Ordinal)=>
                "Windows lost disk trace events. Check disk capture in Performance and wait for a complete interval before comparing servers.",
            "Performance" when detail.EndsWith(" / Trace correlation failed",StringComparison.Ordinal)=>
                "Disk trace events could not be matched. Check Performance for recovery before relying on per-server readings.",
            "Performance" when detail.EndsWith(" / Process attribution incomplete",StringComparison.Ordinal)||detail.EndsWith(" / Process baseline changed",StringComparison.Ordinal)=>
                "Disk activity could not be assigned to the server process tree. Wait for a fresh sample and check the process list in Performance.",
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
            _ when detail is "The game under this launcher changed. Refresh Server Control and confirm the new game before stopping it." or
                "Server identity changed before dispatch. No command was sent. Review the schedule and Server Control again." or
                "Stop Hytale and run the official downloader yourself on the server PC. Verify files in Hytale Manager before starting."=>detail,
            "Server Control"=>"ECC could not confirm server status. Check the server process before retrying.",
            _ when detail is "Run now refused because the reviewed server changed or its identity is missing. Close this dialog and review the running server again." or
                "Run now refused. The reviewed schedule target changed. Refresh Operations and review it again."=>detail,
            "Operations"=>"Check Operations history before repeating a scheduled action.",
            _ when safeArea.StartsWith("AI Agents",StringComparison.Ordinal)&&
                (safeArea.EndsWith("App",StringComparison.Ordinal)||safeArea.EndsWith("Website",StringComparison.Ordinal))=>
                "ECC could not use the configured app or website. Review the provider shortcut in AI Agents on the host and select the app or site again.",
            "Browser update admission"=>detail switch {
                "Check the verified download and version again." or
                "Finish pending changes and operations before installing." or
                "Resolve server recovery and confirm Server Control is connected." or
                "Check players, stop the servers yourself and resolve pending restarts before updating." or
                "Wait for server commands, maintenance or profile changes to finish in Operations." or
                "Wait for game tools and staged server updates to finish." or
                "Wait for the current Discord request to finish before updating." or
                "Server Control is still checking status. Wait for the refresh to finish and retry."=>detail+" No installation started.",
                _=>"Installation was refused before shutdown. Review Updates and check for active servers or tasks."
            },
            "Browser access" when detail.StartsWith("Local request failed") && detail.Contains("JsonException")=>
                "ECC could not parse saved browser settings. Check Config/LanEndpoint.json and the account store, then refresh Settings > Browser access.",
            "Resource planning" when detail.Contains("InvalidDataException")=>
                "ECC rejected the history range or profile selection. Reopen Performance, select each current profile once and retry the estimate.",
            _ when detail=="Server Control returned failed or incomplete status. Check Live Logs before updating."=>detail,
            "ECC Updates" when detail.StartsWith("GitHub refused access (HTTP 403)")=>"GitHub refused access (HTTP 403). Check release visibility or rate limits before retrying Updates.",
            "ECC Updates" when detail.StartsWith("GitHub limited this request (HTTP 429)")=>"GitHub limited this request (HTTP 429). Wait before checking Updates again.",
            "ECC Updates" when detail.StartsWith("GitHub could not find the release")=>"GitHub could not find the release or asset (HTTP 404). Refresh the release in Updates.",
            "ECC Updates" when detail.StartsWith("GitHub returned an invalid release list")=>"GitHub returned an invalid release list. No download started. Retry Check for updates later.",
            "ECC Updates" when detail.StartsWith("GitHub unavailable or timed out")=>"GitHub unavailable or timed out. Check connectivity and retry later in Updates.",
            "ECC Updates"=>"Update interrupted. Review the update history and installed version before retrying.",
            "ECC Updates · VerifyOffline"=>"Offline verification could not confirm this package. Check the release channel, ZIP and matching signature before selecting it again.",
            "Prerequisites"=>"ECC could not verify every required runtime file. Check file access and restart ECC to run the portable repair check.",
            _ when safeArea.StartsWith("Browser tools · ",StringComparison.Ordinal)=>
                "The host did not confirm this browser operation. Refresh the affected profile and compare its saved state before retrying.",
            "Performance"=>"Check available memory, disk space and sensor status in Performance before starting another server.",
            // A local configuration or model fault is unrelated to Discord
            // channel permissions. Do not echo exception text or channel IDs.
            "Discord settings" when detail.StartsWith("Discord settings write failed (",StringComparison.Ordinal)=>
                "Discord settings could not be saved. Check the Windows account and Config folder write access, then retry Save.",
            "Discord · Channels" when detail=="Discord rate limited channel lookup. Keeping saved labels."=>
                "Discord limited channel lookups. Saved channel labels are still in use. Wait before refreshing.",
            "Discord AI" when detail.StartsWith("Local generation unavailable (",StringComparison.Ordinal)=>
                "Local reply generation failed. Check the local model and service before retrying the Discord reply.",
            _ when safeArea.StartsWith("Discord · Connect",StringComparison.Ordinal)&&
                detail=="Bot request failed. Review bot status and channel permissions."=>
                "Bot connection unconfirmed. Check bot status and channel permissions before reconnecting.",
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
            _=>level=="ERROR"?"ECC could not confirm this operation. Open Journal → Activity, search for "+safeArea+" and verify the current state before retrying.":"Check the affected view and recent activity in Journal beside Live Logs."
        };
        if(level=="ERROR" && safeArea.StartsWith("Profiles · Join",StringComparison.Ordinal)){
            message=JoinFailure(detail)+" Open Server Control to retry.";
        }
        Notify(level,message,safeArea+suffix,coalesce:true,correlation:correlation);
    }

    private static readonly System.Text.RegularExpressions.Regex Secret=new(
        @"https?://|(?:password|passwd|secret|token|authorization|api[_-]?key|webhook|device[_-]?code)[""''\s]*[:=]|bearer\s+|[A-Z]:[\\/]|\\\\",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase|System.Text.RegularExpressions.RegexOptions.CultureInvariant|System.Text.RegularExpressions.RegexOptions.NonBacktracking);
    private static bool Sensitive(string value)=>Secret.IsMatch(value);
    private static readonly string[] ToolCompletions=[" Apply "," Restore "," Install "," Download "," ServerUpdate ",
        " UpdateMod "," DownloaderReauthorize "," DownloaderUpdate "," Enable "," Disable "," Uninstall "," Import "," Add "," Toggle "];
    private static string Clean(string value,int limit)=>
        (value.Length<=limit?value:value[..limit]+"…").Replace('\r',' ').Replace('\n',' ');

    internal static void Log(string level,string area,string detail,double? ms=null,
        [System.Runtime.CompilerServices.CallerFilePath] string origin="",
        [System.Runtime.CompilerServices.CallerMemberName] string member="",
        [System.Runtime.CompilerServices.CallerLineNumber] int line=0)
    {
        if(level=="DEBUG"&&!DebugEnabled)return;
        var trace=Volatile.Read(ref current);
        if(trace==null)return;
        // Only the private file needs the code location. Do not send build
        // directories, stack traces or method arguments to a browser or REC.
        string? site=null;
        if((level=="DEBUG"||level=="ERROR")&&line>0){
            var file=Path.GetFileName(origin);
            if(file.EndsWith(".cs",StringComparison.OrdinalIgnoreCase)&&file.Length<=70&&member.Length<=80)
                site=$" | {file}:{line} {member}";
        }
        trace.Enqueue(level,area,detail,ms,site:site);
    }

    // Only host-owned descriptions may supply literal text to the recording
    // or operator alert. Never pass through a worker line or exception text.
    internal static void MonitorError(string area,string message) =>
        Volatile.Read(ref current)?.Enqueue("ERROR",area,message,null,diagnosis:true);
    internal static void Known(string level,string area,string detail,double? ms=null){
        if(level=="DEBUG"&&!DebugEnabled)return;
        Volatile.Read(ref current)?.Enqueue(level,area,detail,ms,true);
    }

    private void Enqueue(string level,string area,string detail,double? ms,bool known=false,bool diagnosis=false,bool fileOnly=false,string? site=null,bool final=false)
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
        // Convert the browser's small, fixed vocabulary before either sink.
        // Unknown resource names may contain private paths or query strings.
        if(area=="Interface failure" && level=="ERROR"){
            detail=InterfaceMessage(detail);
            diagnosis=true;
        }
        if(Sensitive(detail)){detail="Sensitive diagnostic data withheld.";known=false;}
        // The status and transport failure paths already show a dedicated warning.
        // Keep the full journal entry without sending a second generic UI alert.
        bool reportedByControl=area.StartsWith("Server Control · Status · request ",StringComparison.Ordinal)
            || detail.StartsWith("Worker communication failed (",StringComparison.Ordinal);
        // A child step may fail inside an already failed request. Its evidence
        // belongs in the file, while the operator gets one decision to act on.
        // Curated worker history belongs in Journal even with REC off. A failed
        // progress window is historical evidence, not a current install alert.
        bool updateHistory=known && area=="ECC Updates" && detail.StartsWith("Previous update · ",StringComparison.Ordinal);
        if(updateHistory)Remember(level,area,detail,ms);
        else if(diagnosis)Notify(level,detail,area,coalesce:true);
        else if(!fileOnly && (level is "WARN" or "ERROR") && !reportedByControl)Alert(level,area,detail);
        if(!diagnosis && !fileOnly && reportedByControl && level is "WARN" or "ERROR"){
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
        if(!fileOnly&&!updateHistory && level is "DEBUG" or "PERF" or "CONTEXT"){
            if(level=="CONTEXT"&&SharedOutcome(area,detail)){
                Remember(level,area,detail,ms);
            }else if(known && (DesktopPreferences.Recording || area.Contains(" · request ",StringComparison.Ordinal))){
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
                    "PERF" when area=="Performance" && detail is
                        "Wait for the browser to present the shell before drawing charts" or
                        "Prepared performance readings before the first browser paint"=>detail,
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
                    "DEBUG" when area=="Private REC archive" && detail=="Checking desktop storage and file ownership on a background worker."=>detail,
                    "CONTEXT" when area=="Desktop diagnostics" && detail=="Private archive saved. Contains original bytes. Keep private."=>detail,
                    "PERF" when area=="Private REC archive"=>"Time spent checking storage and attempting the private archive.",
                    "PERF" when area.StartsWith("Profiles · Join",StringComparison.Ordinal)=>"Time spent waiting for and reading player connection settings.",
                    "PERF" when detail is "Rendered performance charts" or "Rendered profile history" or
                        "Rendered 30-minute graph and statistics" or "Process tree and disk sample" or
                        "Slowest ten-minute sparkline refresh since the previous report" or
                        "Local AI status check completed" or "Long UI task"=>detail,
                    "PERF" when area=="Frame timing" && detail.StartsWith("Startup sample.",StringComparison.Ordinal)=>"Longest wait for a frame during interface startup.",
                    "PERF" when area=="Frame timing" && detail.StartsWith("Resize sample.",StringComparison.Ordinal)=>"Longest wait for a frame during resize.",
                    "PERF" when area=="Frame timing" && detail.StartsWith("Interaction sample.",StringComparison.Ordinal)=>"Longest wait for a frame during interaction.",
                    "PERF" when area=="LiveLogs" && detail.StartsWith("Rendered ",StringComparison.Ordinal)=>"Time spent rendering incoming log rows.",
                    "DEBUG" when area=="Desktop recording" && detail=="Checking recording storage and exclusive writer access before saving samples."=>detail,
                    "CONTEXT" when area=="Desktop recording" && detail is "Storage recovered. Buffered samples are being written." or
                        "Recording host metrics, drives and diagnostic events." or "Recording is off."=>detail,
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
            fileLoss.Add(level);
            Interlocked.Increment(ref dropped);
            return;
        }
        detail=Clean(detail,1024);
        var timing=ms.HasValue && (ms>0 || level=="PERF")?$" | {ms:F1} ms":"";
        var line=$"{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss.fff zzz} [{level}] {area} | {detail}{timing}{site}";
        // Reserve the extra slot exclusively for the final shutdown marker.
        long queuedAt=Environment.TickCount64;
        int depth=Interlocked.Increment(ref pending);
        if(depth==1)Interlocked.Exchange(ref oldestPending,queuedAt);
        if((depth>Capacity&&!final)||!events.Writer.TryWrite(new(line,critical,queuedAt))){
            Interlocked.Decrement(ref pending);
            if(!critical)Interlocked.Decrement(ref regular);
            fileLoss.Add(level);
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
        "MonitorStopped"=>("PerformanceBridge.ps1","The privileged monitor was stopped"),
        "MonitorOwnerLost"=>("PerformanceBridge.ps1","The launcher exited or could not be checked while waiting for Windows approval"),
        "MonitorIdentity"=>("PerformanceBridge.ps1","The launcher identity changed while awaiting Windows approval"),
        "MonitorTimeout"=>("PerformanceBridge.ps1","No fresh matching monitor sample arrived within 12 seconds"),
        "MonitorUnavailable"=>("PerformanceBridge.ps1","The private monitoring channel could not be opened or read"),
        "InstrumentationFailure"=>("WorkerTiming.ps1","Collected script timings"),
        _=>("","")
    };
    private static readonly Dictionary<string,(long start,long calls,double ms,double peak)> totals=new();
    internal static void Spans(JsonElement reply,string area,bool background,bool parentFailed=false,
        bool handledTool=false,bool optionalLookup=false){
        if(!reply.TryGetProperty("work",out var spans)||spans.ValueKind!=JsonValueKind.Object)return;
        foreach(var entry in spans.EnumerateObject()){
            var (file,label)=DescribeSpan(entry.Name);
            var value=entry.Value;
            if(file.Length==0||value.ValueKind!=JsonValueKind.Object||
               !value.TryGetProperty("calls",out var c)||c.ValueKind!=JsonValueKind.Number||!c.TryGetInt32(out int calls)||
               !value.TryGetProperty("errors",out var e)||e.ValueKind!=JsonValueKind.Number||!e.TryGetInt32(out int errors)||
               !value.TryGetProperty("ms",out var d)||d.ValueKind!=JsonValueKind.Number||!d.TryGetDouble(out var ms)||
               !double.IsFinite(ms)||ms<0||calls<1||errors<0||errors>calls){
                // Count unusable timings without repeating untrusted worker keys in the journal.
                if(Volatile.Read(ref current) is {} trace && Interlocked.Increment(ref trace.rejectedSpans)==1)
                    Known("CONTEXT","Diagnostics","A worker supplied an unknown or invalid timing. Check rejectedSpans in the writer health report. The operation result is unchanged.");
                continue;
            }
            long count=calls;
            double peak=ms;
            if(background&&errors==0&&ms<100&&entry.Name!="MonitorStopped"){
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
            // A worker may send arbitrary data. Carry only the error family
            // and a numeric position. Never echo exception text or a path.
            string? reason=null;
            if(errors>0){
                var kind=value.TryGetProperty("failure",out var cause)&&cause.ValueKind==JsonValueKind.String?cause.GetString():null;
                reason=kind switch {
                    null when entry.Name.StartsWith("Monitor",StringComparison.Ordinal)=>label+". Check local readings in Performance.",
                    null when entry.Name=="InstrumentationFailure"=>"ECC could not record the worker timing totals. Check the parent request in Journal for the operation result. If this repeats, save the journal and restart ECC when the servers are idle.",
                    "denied"=>"Windows denied access. Check the ECC account's permissions for the selected resource.",
                    "missing"=>"A required file or folder was missing. Check the selected installation and profile paths.",
                    "io"=>"Windows could not finish file access. Check the drive, locks and free space.",
                    "timeout"=>"The step missed its deadline. Check the activity and saved state before retrying.",
                    "cancelled"=>"The step was cancelled. Check whether earlier changes were saved.",
                    "invalid"=>"The worker rejected its input. Review the parent request for the affected setting or file.",
                    _=>"The worker did not confirm this step. Check the parent result before repeating the action."
                };
                if(value.TryGetProperty("line",out var line)&&line.ValueKind==JsonValueKind.Number&&
                    line.TryGetInt32(out int n)&&n is >0 and <1000000)
                    reason+=$" PowerShell reported line {n} in the failing call.";
            }
            if(errors>0 && (handledTool || optionalLookup && entry.Name=="Read-ModApi")){
                // The parent result owns the disposition. Preserve the failed
                // step and timing without declaring a second failed request.
                Known("DEBUG",area,$"{file} · {entry.Name} ran {count} time(s).");
                Known("CONTEXT",area,$"{file} · {entry.Name} did not finish {errors} of {count} calls. {reason}");
                Known("PERF",area,$"{file} · {entry.Name} · {count} call(s), slowest batch {peak:F1} ms. Inclusive time",ms);
            }else ReportSpan(area,entry.Name,count,errors,ms,peak,parentFailed,reason);
        }
    }
    private static void ReportSpan(string area,string name,long count,int errors,double ms,double peak,bool parentFailed=false,string? reason=null){
        var (file,label)=DescribeSpan(name);
        Known("DEBUG",area,$"{file} · {name} ran {count} time(s).");
        // Keep the failed stage on disk, including the worker step and request ID.
        // A parent refusal below explains the remedy once in Program and REC.
        if(errors>0)Volatile.Read(ref current)?.Enqueue("ERROR",area,
            $"{file} · {name} raised {errors} error(s) in {count} call(s). {reason}",null,fileOnly:parentFailed,diagnosis:!parentFailed);
        Known("CONTEXT",area,errors==0?label+".":name.StartsWith("Monitor",StringComparison.Ordinal)?
            "ECC is switching to local counters. Some disk readings may be unavailable.":
            $"{file} · {name} could not finish {errors} of {count} calls. The parent request determines whether anything changed.");
        Known("PERF",area,$"{file} · {name} · {count} call(s), slowest batch {peak:F1} ms. Inclusive time",ms);
    }
    // Older profile and editor replies contain a mix of fixed refusals and
    // dynamic text. Only the fixed vocabulary can become public activity.
    private static string DocumentReason(JsonElement reply,bool config){
        string? message=reply.TryGetProperty("error",out var cause)&&cause.ValueKind==JsonValueKind.String?cause.GetString():null;
        if(!config)return message switch {
            "Profile changed or disappeared. Reload profiles before saving."=>"profile_changed",
            "Minimum RAM exceeds maximum RAM."=>"profile.ram",
            "Warning must be shorter than the restart interval."=>"profile.restart",
            "Another profile uses that name." or "Choose another profile name."=>"profile.name",
            "Enter a launch file."=>"profile.launcher",
            _=>"profile.review"
        };
        if(reply.TryGetProperty("access",out var access)&&access.ValueKind==JsonValueKind.String&&access.GetString()=="denied")return "config.denied";
        return message switch {
            "The profile changed. Reload ECC before editing its files."=>"profile_changed",
            "This file changed on disk. Reload it before saving." or "The current file changed. Reload before reviewing history."=>"config.stale",
            "Another running or recovering server shares this file. Stop that server and finish recovery before restoring this config."=>"config.shared",
            "Invalid JSON or XML. Correct the syntax before saving." or "JSON content cannot be empty."=>"config.syntax",
            "File unavailable. Refresh the config list." or "No accessible local config folder. Check the profile path or start the game to generate its files."=>"config.missing",
            "Some characters cannot be saved in the original encoding."=>"config.encoded",
            "Saved on disk, but rebuilding the editor failed. Reload to inspect the saved file."=>"config.saved",
            "Configuration tools could not load. Check the ECC installation."=>"config.setup",
            "Recovery copy missing or invalid." or "Recovery details invalid." or "Recovery copy failed verification. Nothing was restored." or
                "The recovery copy failed syntax validation. The current file has not changed."=>"config.recovery",
            _ when message?.Contains("editor limit of 1 MB.",StringComparison.Ordinal)==true=>"config.size",
            _=>"config.review"
        };
    }
    // Use the request's existing correlation area. No raw worker messages, command lines or paths.
    internal static string? Worker(JsonElement reply,string area,string script)
    {
        if(!System.Text.RegularExpressions.Regex.IsMatch(script,@"\A[A-Za-z0-9_-]{1,64}\.ps1\z"))script="Worker.ps1";
        bool ok=reply.TryGetProperty("ok",out var flag)&&flag.ValueKind==JsonValueKind.True;
        // Verification can return a valid report that identifies a blocking file.
        // Preserve that distinction instead of treating a well-formed reply as success.
        string? failure=null;
        if(!ok && script=="SettingsBridge.ps1")failure=SettingsReason(reply);
        if(!ok && script=="GameToolsBridge.ps1"){
            if(reply.TryGetProperty("toolReason",out var kind) && kind.ValueKind==JsonValueKind.String &&
               kind.GetString() is {Length: <=64} toolCode && toolCode.StartsWith("tool.",StringComparison.Ordinal) &&
               Explain(toolCode)!=null)failure=toolCode;
            else if(reply.TryGetProperty("error",out var error) && error.ValueKind==JsonValueKind.String)
                failure=error.GetString() switch {
                    "Downloader timed out. Retry and complete any browser approval before it expires."=>"tool.timeout",
                    "Windows could not start the downloader. Check its path and executable permissions."=>"tool.spawn",
                    "Mod replacement completed but cleanup failed. Inspect recovery files and refresh before retrying."=>"tool.cleanup",
                    "Profile changed. Reload ECC before using game tools."=>"profile_changed",
                    _=>null
                };
        }
        if(script=="ProfileBridge.ps1" && reply.TryGetProperty("profileReason",out var role) &&
           role.ValueKind==JsonValueKind.String && role.GetString() is {Length: <=64} reasonCode &&
           reasonCode.StartsWith("profile_",StringComparison.Ordinal) && Explain(reasonCode)!=null)failure=reasonCode;
        // Verify may probe optional locations and continue with a working file.
        // Its final report distinguishes those misses from a blocked profile.
        bool profileCheck=area.StartsWith("Profiles · Verify",StringComparison.Ordinal) ||
            area.StartsWith("Profiles · Join",StringComparison.Ordinal);
        if(!ok && failure==null && !profileCheck && script is ("ConfigBridge.ps1" or "ProfileBridge.ps1"))
            failure=DocumentReason(reply,script=="ConfigBridge.ps1");
        bool toolRequest=script=="GameToolsBridge.ps1";
        bool cancelled=toolRequest&&ok&&reply.TryGetProperty("result",out var outcome)&&outcome.ValueKind==JsonValueKind.Object&&
            outcome.TryGetProperty("cancelled",out var stopped)&&stopped.ValueKind==JsonValueKind.True;
        Spans(reply,area,false,!ok || failure!=null || profileCheck,
            cancelled||failure?.StartsWith("tool.mod",StringComparison.Ordinal)==true,toolRequest&&ok);
        if(cancelled){
            Known("CONTEXT",area,"The tool request was cancelled. Check the current state before trying again.");
            Known("PERF",area,"Tool request ended without confirming completion.",
                reply.TryGetProperty("workerMs",out var duration)&&duration.ValueKind==JsonValueKind.Number&&
                duration.TryGetDouble(out double time)&&double.IsFinite(time)&&time>=0?time:null);
            return null;
        }
        if(!reply.TryGetProperty("workerMs",out var total)||total.ValueKind!=JsonValueKind.Number||
           !total.TryGetDouble(out var elapsed)||!double.IsFinite(elapsed)||elapsed<0){
            if(failure!=null){
                Known("PERF",area,script+" did not supply a valid clock reading. Worker duration is unknown.");
                return ReportFailure(area,failure,null,reply);
            }
            if(!ok && area.StartsWith("Profiles · Join",StringComparison.Ordinal))
                Log("ERROR",area,JoinFailure(reply.TryGetProperty("error",out var cause)&&cause.ValueKind==JsonValueKind.String?cause.GetString():null));
            Log("WARN",area,script+" returned no usable duration. Check that the worker matches the installed host.");
            return null;
        }
        double start=0;
        bool ready=reply.TryGetProperty("setupMs",out var setup)&&setup.ValueKind==JsonValueKind.Number &&
            setup.TryGetDouble(out start) && double.IsFinite(start) && start>=0 && start<=elapsed;
        // Lock wait is part of setup time, not an additional duration to sum.
        if(script=="SettingsBridge.ps1" && reply.TryGetProperty("lockMs",out var wait) &&
           wait.ValueKind==JsonValueKind.Number && wait.TryGetDouble(out var waitMs) && waitMs>=0 && waitMs<=elapsed)
            Known("PERF",area,"Waiting for the settings lock within worker setup",waitMs);
        if(failure!=null){
            // Report a single duration and keep the breakdown even on failure.
            Known("PERF",area,script+(ready?$" setup {start:F1} ms, operation {elapsed-start:F1} ms.":" setup interrupted.")+" Total script time before reply encoding",elapsed);
            return ReportFailure(area,failure,null,reply);
        }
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
        // For legacy tool refusals the channel owns the one operator alert.
        else if(!ok && script is "GameToolsBridge.ps1" or "CommandCatalog.ps1")
            Known("CONTEXT",area,job+" stopped. The channel will report the worker refusal for this request.");
        else Known(ok?"CONTEXT":"ERROR",area,job+(ok?" finished.":" failed. Review the request result before retrying."));
        Known("PERF",area,script+(ready?$" setup {start:F1} ms, operation {elapsed-start:F1} ms.":" setup interrupted.")+" Total script time before reply encoding",elapsed);
        return null;
    }
    // Only fixed host messages are accepted here. A refusal before dispatch
    // has a known outcome. It is safe to explain that no command was sent.
    internal static void RefusedBeforeDispatch(string area,string reason,double elapsed){
        Known("DEBUG",area,"Attempt 1 ended during local admission. No worker call or retry.");
        Known("CONTEXT",area,"ECC stopped before sending the command. This request made no change to the game.");
        Volatile.Read(ref current)?.Enqueue("ERROR",area,reason,null,diagnosis:true);
        Known("PERF",area,"Elapsed time through refusal including any wait for access",elapsed);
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
                    StorageInventory.CheckOwnership(storageRoot);
                    GuardJournalPath(dir);
                    Directory.CreateDirectory(dir);
                    GuardJournalPath(dir);
                    // Each retry uses a fresh segment. A partially written batch
                    // may appear twice after recovery rather than silently vanish.
                    var path=Path.Combine(dir,$"{name}-{part++:D3}.log");
                    await using var stream=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.Read,32768,true);
                    await using var output=new StreamWriter(stream,new UTF8Encoding(false),16384);
                    do{
                        if(count==0){
                            batch.Clear();
                            while(count<256&&events.Reader.TryRead(out var entry)){
                                if(count==0)Interlocked.Exchange(ref oldestPending,entry.QueuedAt);
                                batch.AppendLine(entry.Text);
                                count++;
                                if(!entry.Critical)normal++;
                            }
                        }
                        // The segment may have stayed open across a profile change.
                        StorageInventory.CheckOwnership(storageRoot);
                        DiagnosticExports.Verify(stream.SafeFileHandle,path);
                        bool recovering=state=="Retrying";
                        long lost=Interlocked.Read(ref dropped), errors=Interlocked.Read(ref droppedErrors);
                        string? warning=lost>reported?$"Queue full. Skipped {lost-reported} records including {errors-reportedErrors} errors. Total skipped this session: {lost}.":null;
                        const string restored="Desktop journal recovered. Retried pending records may overlap a partially written segment.";
                        if(recovering)await output.WriteLineAsync($"{DateTimeOffset.Now:O} [CONTEXT] Diagnostics | {restored}");
                        if(warning!=null)await output.WriteLineAsync($"{DateTimeOffset.Now:O} [WARN] Diagnostics | {warning}");
                        await output.WriteAsync(batch);
                        await output.FlushAsync();
                        Interlocked.Exchange(ref lastFlush,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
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
                }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or System.Security.SecurityException or NotSupportedException or ArgumentException or InvalidDataException or JsonException or InvalidOperationException or System.ComponentModel.Win32Exception){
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
        Enqueue("CONTEXT","Shutdown","Closing the desktop session.",null,final:true);
        events.Writer.TryComplete();
        dirty.Writer.TryComplete();
        closingSignal.Release();
        if(!Task.WaitAll([writer,saver],TimeSpan.FromSeconds(2)))
            Console.Error.WriteLine($"Desktop journal shutdown timed out with {Volatile.Read(ref pending)} unconfirmed records.");
    }
}
