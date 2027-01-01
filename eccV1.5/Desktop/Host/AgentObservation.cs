using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Ecc.Desktop;

internal static class AgentObservation
{
    // The caller resolves the authorized profile. Never serialize a worker row,
    // including its roster, paths, login prompts, errors or console text.
    internal static object Project(JsonElement packet,string prefix,string? dataRoot=null,object? recordingStatus=null,bool reportFailure=true)
    {
        const string area="Agent observation";
        var timer=Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG",area,"Checking scoped server snapshot.");
        try {
            var servers=Field(packet,"servers");
            var logs=Field(packet,"logs");
            if(prefix is not {Length: >=1 and <=32} ||
               prefix.Any(c=>!char.IsAsciiLetterOrDigit(c)&&c!='_'&&c!='-') ||
               !True(packet,"ok") || servers.ValueKind!=JsonValueKind.Array ||
               servers.GetArrayLength()>4096 || logs.ValueKind!=JsonValueKind.Array ||
               logs.GetArrayLength()>1024) throw new InvalidDataException(InvalidSnapshot);

            JsonElement selected=default;
            foreach(var row in servers.EnumerateArray()){
                if(!Matches(row,prefix))continue;
                if(selected.ValueKind!=JsonValueKind.Undefined)throw new InvalidDataException(DuplicateProfile);
                selected=row;
            }
            var online=True(selected,"online")&&!True(selected,"unknown")&&!True(selected,"launcherPending");
            var state=selected.ValueKind==JsonValueKind.Undefined?"notListed":
                True(selected,"unknown")?"unknown":True(selected,"launcherPending")?"launcherPending":
                !online?"unknown":True(selected,"readyExpired")?"readinessExpired":
                True(selected,"joinable")?"joinable":"running";
            long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            long? started=Number(selected,"started");
            long? uptimeSeconds=online && started>0 && started<=now?(now-started)/1000:null;
            long? observed=Number(selected,"playersObserved"), count=Number(selected,"players");
            long? players=online && observed>0 && observed<=now && observed>=started &&
                Number(selected,"playersUntil")>now && count is >=0 and <=int.MaxValue?count:null;

            var tree=Field(selected,"tree");
            long? sample=Number(tree,"time");
            bool fresh=uptimeSeconds.HasValue && sample>=started && sample<=now && now-sample<=5000;
            double? cpuPercent=fresh?Metric(tree,"cpu",100):null;
            double? ramGiB=fresh?Metric(tree,"ram",1048576):null;
            int info=0,warnings=0,errors=0,other=0,missing=0,failed=0;
            var logReview=new Queue<object>(10);
            foreach(var entry in logs.EnumerateArray()){
                if(!Matches(entry,prefix))continue;
                var level=Allowed(entry,"level","INFO","WARN","ERROR")??"other";
                if(level=="INFO")info++;
                else if(level=="WARN")warnings++;
                else if(level=="ERROR")errors++;
                else other++;
                var logEvent=Allowed(entry,"logEvent","loading","missing","failed","reset","resumed");
                if(logEvent=="missing")missing++;
                if(logEvent=="failed")failed++;
                if(dataRoot!=null && (logEvent!=null || level is "WARN" or "ERROR")){
                    if(logReview.Count==10)logReview.Dequeue();
                    logReview.Enqueue(new {level,logEvent});
                }
            }
            DesktopTrace.Log("CONTEXT",area,"Prepared one profile summary without console text.");
            var counts=new {info,warnings,errors,other,missing,failed};
            // Provider requests use the narrow overload. Extended observations stay in desktop Inspect.
            if(dataRoot==null)return new {prefix,state,uptimeSeconds,players,cpuPercent,ramGiB,logs=counts};
            var profile=new {
                knownGame=Allowed(selected,"knownGame","Minecraft","ProjectZomboid","Valheim","Hytale",
                    "Palworld","Satisfactory","7DaysToDie","SPT","Terraria","Rust","Ark"),
                autoRestart=Flag(selected,"autoRestart")
            };
            var queue=ReadOperations(dataRoot,prefix);
            var recorder=JsonSerializer.SerializeToElement(recordingStatus);
            // Host recorder health only. Its history, samples and diagnostic events span profiles.
            var recording=recordingStatus==null?null:new {
                enabled=Flag(recorder,"enabled"),
                state=Allowed(recorder,"state","Pending","Active","Blocked","Failed","Stopping","Off"),
                outcome=Allowed(recorder,"outcome","Idle","Delayed","Failed","Recording","Stopped","Interrupted")
            };
            return new {prefix,state,uptimeSeconds,players,cpuPercent,ramGiB,logs=counts,
                logReview,profile,queue,recording};
        } catch(InvalidDataException ex){
            // An attached agent request reports the refusal with its request ID.
            // Standalone readers keep their existing local diagnostic.
            if(reportFailure)DesktopTrace.Log("ERROR",area,ex.Message==DuplicateProfile?DuplicateProfile:InvalidSnapshot);
            throw;
        } finally {
            DesktopTrace.Log("PERF",area,"Scoped server projection duration",timer.Elapsed.TotalMilliseconds);
        }
    }

    // Read one bounded snapshot of ScheduleStore's atomically replaced ledger.
    // A missing or unreadable ledger is unknown, never an assertion of an empty queue.
    internal static object Activity(string root,string prefix,int page,object? status,
        bool manual,bool editing,bool staged){
        if(page is <1 or >52)throw Invalid();
        // Recording samples and events span profiles. Return only host writer health
        // for an explicit local history request, never destinations or event counts.
        var rows=Field(JsonSerializer.SerializeToElement(status),"history");
        var sessions=new List<object>(10);
        bool available=rows.ValueKind==JsonValueKind.Array && rows.GetArrayLength()<=64;
        if(available){
            foreach(var item in rows.EnumerateArray().Skip((page-1)*10).Take(10)){
                var start=Field(item,"startedUtc");
                var outcome=Allowed(item,"outcome","Stopped","Interrupted","Failed");
                var written=Number(item,"written");
                if(start.ValueKind!=JsonValueKind.String||!start.TryGetDateTime(out var stamp)||
                    stamp.Kind!=DateTimeKind.Utc||outcome==null||written is not >=0){
                    available=false;
                    break;
                }
                sessions.Add(new {startedUtc=stamp,written,outcome});
            }
        }
        return new {page,manual,editing,staged,queue=ReadOperations(root,prefix,page),
            sessions=available?sessions:null,moreSessions=available&&rows.GetArrayLength()>10*page};
    }
    private static object? ReadOperations(string root,string prefix,int page=1){
        try{
            string dir=Path.Combine(root,"Config"), path=Path.Combine(dir,"DesktopOperations.json");
            if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0 ||
               (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)return null;
            using var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete);
            long size=file.Length;
            if(size is <=0 or >2097152)return null;
            byte[] bytes=new byte[size];
            file.ReadExactly(bytes);
            var json=bytes.AsMemory(bytes.AsSpan().StartsWith(Encoding.UTF8.Preamble)?3:0);
            using var doc=JsonDocument.Parse(json,new JsonDocumentOptions{MaxDepth=12,AllowDuplicateProperties=false});
            var ledger=doc.RootElement;
            var schedules=Field(ledger,"schedules");
            var events=Field(ledger,"history");
            if(Number(ledger,"schema")!=1 || schedules.ValueKind!=JsonValueKind.Array || schedules.GetArrayLength()>512 ||
               events.ValueKind!=JsonValueKind.Array || events.GetArrayLength()>512)return null;
            int enabledSchedules=0,pausedSchedules=0;
            foreach(var item in schedules.EnumerateArray()){
                if(!Matches(item,prefix))continue;
                if(Flag(item,"enabled") is not bool enabled || Allowed(item,"kind","Start","Stop","Restart")==null)return null;
                if(enabled)enabledSchedules++;else pausedSchedules++;
            }
            var history=new List<object>(10);
            int skip=(page-1)*10;
            bool more=false;
            foreach(var item in events.EnumerateArray()){
                if(!Matches(item,prefix))continue;
                if(skip-->0)continue;
                if(history.Count==10){more=true;break;}
                var kind=Allowed(item,"kind","Start","Stop","Restart");
                var status=Allowed(item,"status","Succeeded","Failed","Skipped","Interrupted");
                var time=Number(item,"time");
                if(kind==null || status==null || time is not (>0 and <=253402300799999))return null;
                history.Add(new {kind,status,time});
            }
            return new {enabledSchedules,pausedSchedules,history,more};
        }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or JsonException){
            return null;
        }
    }
    private static string? Allowed(JsonElement row,string name,params ReadOnlySpan<string> choices){
        var field=Field(row,name);
        if(field.ValueKind==JsonValueKind.String)
            foreach(string choice in choices)if(field.ValueEquals(choice))return choice;
        return null;
    }
    private static bool? Flag(JsonElement row,string name)=>Field(row,name).ValueKind switch {
        JsonValueKind.True=>true,JsonValueKind.False=>false,_=>null
    };
    internal const string DuplicateProfile="Server status lists this profile more than once. Refresh server status and verify the profile appears only once before retrying.";
    internal const string InvalidSnapshot="Server status is incomplete or invalid. Refresh server status and verify the selected profile before retrying.";
    private static InvalidDataException Invalid()=>new("Scoped server snapshot unavailable.");
    private static JsonElement Field(JsonElement row,string name)=>
        row.ValueKind==JsonValueKind.Object && row.TryGetProperty(name,out var value)?value:default;
    private static bool True(JsonElement row,string name)=>Field(row,name).ValueKind==JsonValueKind.True;
    private static long? Number(JsonElement row,string name){
        var value=Field(row,name);
        return value.ValueKind==JsonValueKind.Number && value.TryGetInt64(out long number)?number:null;
    }
    private static double? Metric(JsonElement tree,string name,double max){
        var value=Field(tree,name);
        return value.ValueKind==JsonValueKind.Number && value.TryGetDouble(out double n) &&
            n>=0 && n<=max?Math.Round(n,2):null;
    }
    private static bool Matches(JsonElement row,string prefix){
        var key=Field(row,"prefix");
        return key.ValueKind==JsonValueKind.String && key.GetString() is string name &&
            name.Length==prefix.Length && name.All(char.IsAscii) && prefix.Equals(name,StringComparison.OrdinalIgnoreCase);
    }
}
