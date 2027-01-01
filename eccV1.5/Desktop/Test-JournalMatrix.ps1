# Run in fresh pwsh 7.6+ from the desktop project root.
$ErrorActionPreference='Stop'
$files='DesktopTrace','DesktopRecording','DesktopPreferences','DiagnosticExports' | ForEach-Object { "Desktop/Host/$_.cs" }
$source=foreach($file in $files){
    $body=(Get-Content -Raw -LiteralPath $file).Split('namespace Ecc.Desktop;')[1]
    $body.Split('internal sealed partial class DesktopWindow')[0]
}
$source += & "$PSScriptRoot/Test-StorageGuards.ps1"
Add-Type -TypeDefinition (@'
#nullable enable
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Channels;
using System.Threading.Tasks;
namespace Ecc.Desktop;
public static class JournalMatrix {
    public static int Login(string root,bool rec){
        DesktopPreferences.Recording=rec;
        using var trace=new DesktopTrace(root,true);
        JsonElement[] Rows()=>JsonSerializer.SerializeToElement(DesktopTrace.Incidents()).EnumerateArray().ToArray();
        JsonElement[] Open()=>Rows().Where(r=>!r.GetProperty("resolved").GetBoolean()).ToArray();
        JsonElement Poll(string state,long expires=1000)=>JsonSerializer.SerializeToElement(new[]{
            new {prefix="HY_TEST",online=true,started=9,login=new{state,text="CANARY",joinable=false},
                device=new{url="https://CANARY",code="CANARY",expires}}});
        var pending=Poll("Pending");
        DesktopTrace.ObserveProfiles(Poll("Pending",0));
        for(int i=0;i<500;i++)DesktopTrace.ObserveProfiles(pending);
        var row=Open().Single();
        long id=row.GetProperty("id").GetInt64();
        if(row.GetProperty("profile").GetString()!="HY_TEST"||row.GetProperty("count").GetInt32()!=1||
           !row.GetProperty("detail").GetString()!.Contains("expires")||DesktopTrace.ChangeIncident(id,"reopen")||
           !DesktopTrace.ChangeIncident(id,"acknowledge")||!DesktopTrace.ChangeIncident(id,"resolve"))
           throw new Exception("Pending server login grouping");
        DesktopTrace.ObserveProfiles(pending);
        if(Open().Length!=0||DesktopTrace.JournalView(JsonSerializer.SerializeToElement(new{id,action="reopen"}))==null||
           Open().Single().GetProperty("acknowledged").GetBoolean())throw new Exception("Manual reopen and poll suppression");
        DesktopTrace.ObserveProfiles(Poll("Expired"));
        if(!Open().Single().GetProperty("detail").GetString()!.Contains("expired"))throw new Exception("Expired login");
        DesktopTrace.ObserveProfiles(Poll("Pending",2000));
        if(Open().Single().GetProperty("count").GetInt32()!=2)throw new Exception("New login attempt");
        DesktopTrace.ObserveProfiles(Poll("Succeeded"));
        if(Open().Length!=0||Rows().Length!=2||!Rows().All(r=>r.GetProperty("history").EnumerateArray().Last()
            .GetProperty("action").GetString()=="cleared"))throw new Exception("Login clearance");
        const string area="Game tools · Hytale DownloaderReauthorize for [HY_TEST] · request ";
        DesktopTrace.Log("CONTEXT",area+"13","Downloader is waiting for device approval.");
        DesktopTrace.Log("CONTEXT",area+"12","The local game tool completed.");
        if(Open().Length!=1)throw new Exception("Stale downloader result cleared a newer request");
        DesktopTrace.Log("CONTEXT",area+"13","The local game tool completed.");
        DesktopTrace.Server("Server Control · Preflight for [HY_TEST] · request 99","Preflight",
            JsonSerializer.SerializeToElement(new{ok=true}),0,Stopwatch.StartNew(),0);
        var done=Rows().Single(r=>r.GetProperty("level").GetString()=="CONTEXT");
        var view=JsonSerializer.Serialize(DesktopTrace.JournalView());
        if(Open().Length!=0||DesktopTrace.ChangeIncident(done.GetProperty("id").GetInt64(),"reopen")||
           view.Contains("CANARY")||done.TryGetProperty("Request",out _))throw new Exception("Login redaction, clearance or completion");
        return Rows().Length;
    }
    // Replay the real desktop worker replies through the host's single alert path.
    // Never use machine settings or write a successful Save during this test.
    public static object PhaseA(string root,bool rec,string input){
        DesktopPreferences.Verbose=DesktopTrace.DebugEnabled=true;
        DesktopPreferences.Recording=rec;
        using var trace=new DesktopTrace(root,true);
        var replies=JsonSerializer.Deserialize<JsonElement[]>(input)!;
        var remedies=new[]{"2 MiB","stale draft","JSON object","PollIntervalSeconds"};
        var details=new List<string>();
        if(replies.Length!=remedies.Length)throw new Exception("Missing refusal fixtures");
        for(int i=0;i<replies.Length;i++){
            var area="Global Settings · "+(i==1?"Save":"Get")+" · request "+(11+i);
            var diagnosis=DesktopTrace.Worker(replies[i],area,"SettingsBridge.ps1");
            if(diagnosis==null||!diagnosis.Contains(remedies[i]))throw new Exception($"Fixture {i}: {diagnosis}");
            details.Add(diagnosis);
            var streams=new List<object[]>{DesktopTrace.Recent(0),DesktopTrace.Journal()};
            if(rec)streams.Add(DesktopTrace.TakeRecordingEvents());
            foreach(var stream in streams){
                var rows=JsonSerializer.SerializeToElement(stream).EnumerateArray()
                    .Where(r=>r.GetProperty("area").GetString()==area).ToArray();
                if(rows.Count(r=>r.GetProperty("level").GetString()=="ERROR"&&r.GetProperty("detail").GetString()==diagnosis)!=1||
                   rows.Count(r=>r.GetProperty("level").GetString()=="ERROR")!=1)
                    throw new Exception("Expected one actionable alert for "+area);
                if(rec && new[]{"DEBUG","PERF","CONTEXT"}.Any(level=>!rows.Any(r=>r.GetProperty("level").GetString()==level)))
                    throw new Exception("Incomplete recording for "+area);
            }
        }
        DesktopTrace.Log("ERROR","Interface failure","Browser load wizard.js");
        DesktopTrace.Log("ERROR","Interface failure","Browser load CANARY.js");
        DesktopTrace.BrowserFailure(233,42,"stop","deliveryUnknown","execute","remote.js",5100);
        DesktopTrace.BrowserFailure(233,43,"CANARY","CANARY","execute","CANARY",5100);
        var stop=JsonSerializer.Serialize(DesktopTrace.Recent(0));
        if(!stop.Contains("web-233")||!stop.Contains("did not resend"))throw new Exception("Missing browser delivery boundary");
        var exception=new TimeoutException("CANARY");
        var first=DesktopTrace.SampleFailure(false,exception,500,null);
        for(int n=0;n<3;n++)DesktopTrace.SampleFailure(false,exception,500,first);
        JsonElement Poll()=>JsonSerializer.SerializeToElement(DesktopTrace.Incidents()).EnumerateArray()
            .Single(r=>r.GetProperty("area").GetString()=="Performance · Host sampling");
        int Alerts()=>JsonSerializer.SerializeToElement(DesktopTrace.Recent(0)).EnumerateArray()
            .Count(r=>r.GetProperty("level").GetString()=="ERROR"&&r.GetProperty("area").GetString()=="Performance · Host sampling");
        if(Alerts()!=1||Poll().GetProperty("count").GetInt32()!=4)throw new Exception("Repeated polling error");
        DesktopTrace.SampleRecovered(false,first);
        if(!Poll().GetProperty("resolved").GetBoolean())throw new Exception("Poll did not recover");
        DesktopTrace.SampleFailure(false,exception,500,null);
        if(Alerts()!=2||Poll().GetProperty("resolved").GetBoolean())throw new Exception("Poll did not reopen");
        DesktopTrace.Failure("Server Control · Stop for [HY] · request 15","server.timeout",100);
        var early=DesktopTrace.TransportFailure("Server Control · Start for [HY] · request 25","server.bootstrap",10,37);
        var parse=DesktopTrace.TransportFailure("Global Settings · Get · request 26","settings.response",15,null,
            new JsonException("CANARY","CANARY",2,19));
        if(!early.Contains("No game command was sent")||!early.Contains("exit code 37")||
           !parse.Contains("line 3, byte offset 19"))throw new Exception("Missing transport evidence");
        var updateCases=new (Exception error,string expected)[]{
            (new InvalidOperationException("A recovery transaction is pending."),"update.pending"),
            (new InvalidOperationException("A fixed drive is required."),"update.drive"),
            (new IOException("Insufficient backup space."),"update.capacity"),
            (new UnauthorizedAccessException("CANARY"),"update.denied"),
            (new InvalidDataException("CANARY"),"update.verify"),
            (new FileNotFoundException("CANARY"),"update.missing")
        };
        int request=16;
        foreach(var test in updateCases){
            var code=DesktopTrace.UpdateRefusal(test.error,false);
            if(code!=test.expected)throw new Exception("Incorrect update diagnostic");
            DesktopTrace.Failure("ECC Updates · InstallUpdate · request "+request++,code,5);
        }
        var downloader=DesktopTrace.Worker(JsonSerializer.SerializeToElement(new {
            ok=false,toolReason="tool.login",toolExit=17,error="CANARY",workerMs=5
        }),"Game tools · Hytale for [HY] · request 22","GameToolsBridge.ps1");
        var key=DesktopTrace.Worker(JsonSerializer.SerializeToElement(new {
            ok=false,toolReason="tool.curseKey",error="CANARY",workerMs=5
        }),"Game tools · Mod Search for [MCSV] · request 23","GameToolsBridge.ps1");
        var profile=DesktopTrace.Worker(JsonSerializer.SerializeToElement(new {
            ok=true,profileReason="profile_java_missing",workerMs=5
        }),"Profiles · Verify for [HY] · request 24","ProfileBridge.ps1");
        foreach(var reason in new[]{"profile_java_auto_missing","profile_java_review_missing","profile_java_missing"}){
            var note=DesktopTrace.Worker(JsonSerializer.SerializeToElement(new {
                ok=true,profileReason=reason,workerMs=5
            }),"Profiles · Verify for [HY] · request 25","ProfileBridge.ps1");
            if(note?.Contains("JAVA_HOME")!=true||note.Contains("first launch")||
               note.Contains("selected Java")!=(reason=="profile_java_missing"))throw new Exception(reason);
        }
        if(downloader?.Contains("exit code 17")!=true||key?.Contains("Settings > CurseForge")!=true||
           profile?.Contains("Java executable")!=true)throw new Exception("Worker diagnosis missing");
        DesktopTrace.Spans(JsonSerializer.SerializeToElement(new {work=new {CANARY=new {ms=5}}}),"Test",false);
        var text=JsonSerializer.Serialize(new {program=DesktopTrace.Recent(0),journal=DesktopTrace.Journal(),
            recEvents=DesktopTrace.TakeRecordingEvents(),incidents=DesktopTrace.Incidents()});
        if(!text.Contains("wizard.js")||!text.Contains("Delivery is unknown")||text.Contains("CANARY")||
            JsonSerializer.SerializeToElement(DesktopTrace.Health()).GetProperty("rejectedSpans").GetInt64()<1)
            throw new Exception("Incorrect interface, transport or span reporting");
        return new {rec,details,updateCases=updateCases.Length,downloader,key,profile};
    }
    public static int Incidents(string root){
        DesktopPreferences.Recording=false;
        using var trace=new DesktopTrace(root,true);
        JsonElement[] Rows()=>JsonSerializer.SerializeToElement(DesktopTrace.Incidents()).EnumerateArray().ToArray();
        const string area="Server Control · Start for [FIX]";
        void Fail(int i)=>DesktopTrace.Log("ERROR",area+" · request "+i,"CANARY");
        Fail(1);Fail(2);
        var row=Rows().Single();
        long id=row.GetProperty("id").GetInt64();
        if(row.GetProperty("count").GetInt32()!=2||row.GetProperty("profile").GetString()!="FIX"||
            row.GetProperty("area").GetString()!=area||!row.GetProperty("detail").GetString()!.Contains("Start unconfirmed")||
            row.GetProperty("firstTime").GetInt64()>row.GetProperty("time").GetInt64()||DesktopTrace.Recent(0).Length!=1)
            throw new Exception("Incident grouping, profile, timestamp or popup suppression");
        var view=JsonSerializer.SerializeToElement(DesktopTrace.JournalView());
        if(view.GetProperty("events").GetArrayLength()<1||view.GetProperty("incidents").GetArrayLength()!=1||
           !view.GetProperty("writer").TryGetProperty("state",out _)||
           DesktopTrace.JournalView(JsonSerializer.SerializeToElement(new {id="bad",action="resolve"}))!=null||
           DesktopTrace.JournalView(JsonSerializer.SerializeToElement(new {id,action="delete"}))!=null)
           throw new Exception("Journal view and action contract");
        var acknowledged=JsonSerializer.SerializeToElement(DesktopTrace.JournalView(JsonSerializer.SerializeToElement(new {id,action="acknowledge"})));
        if(!acknowledged.GetProperty("incidents")[0].GetProperty("acknowledged").GetBoolean()||
           DesktopTrace.ChangeIncident(0,"resolve")||DesktopTrace.ChangeIncident(id,"acknowledge")||
           !DesktopTrace.ChangeIncident(id,"resolve")||DesktopTrace.ChangeIncident(id,"resolve"))
            throw new Exception("Incident action checks");
        row=Rows().Single();
        if(!row.GetProperty("acknowledged").GetBoolean()||!row.GetProperty("resolved").GetBoolean()||
           row.GetProperty("acknowledgedAt").GetInt64()<=0||row.GetProperty("resolvedAt").GetInt64()<=0)
            throw new Exception("Acknowledgement and resolution");
        Fail(3);
        row=Rows().Single();
        if(row.GetProperty("id").GetInt64()!=id||row.GetProperty("count").GetInt32()!=3||
           row.GetProperty("acknowledged").GetBoolean()||row.GetProperty("resolved").GetBoolean()||
           !row.GetProperty("history").EnumerateArray().Select(item=>item.GetProperty("action").GetString())
              .SequenceEqual(new[]{"acknowledge","resolve","reopen"}))throw new Exception("Recurrence history");
        DesktopPreferences.Recording=true;
        for(int i=4;i<=9;i++){
            DesktopTrace.ChangeIncident(id,"resolve");
            Fail(i);
        }
        if(Rows().Single().GetProperty("history").GetArrayLength()!=8)throw new Exception("Incident history limit");
        DesktopTrace.Log("WARN",area+" · request 21","CANARY");
        DesktopTrace.Log("ERROR","Server Control · Start for [OTHER] · request 22","CANARY");
        DesktopTrace.Log("ERROR","Game tools · Mod Apply for [FIX]","Backup verification failed. CANARY");
        DesktopTrace.Log("ERROR","Game tools · SptMod Download for [FIX]","CANARY");
        DesktopTrace.Log("ERROR","Discord · Send · request 23","CANARY");
        DesktopTrace.Log("CONTEXT","Game tools · Hytale DownloaderReauthorize for [FIX]","Downloader is waiting for device approval.");
        DesktopTrace.Log("WARN","Performance","CANARY");
        DesktopTrace.Log("ERROR","Config Editor · Save for [FIX]","CANARY");
        DesktopTrace.Log("ERROR","ECC Updates","CANARY");
        DesktopTrace.Log("CONTEXT",area,"Server worker confirmed the operation.");
        DesktopTrace.Log("CONTEXT",area,"Server worker confirmed the operation. CANARY");
        var rows=Rows();
        var text=JsonSerializer.Serialize(rows);
        if(rows.Length!=11||text.Contains("CANARY")||text.Contains("request 2")||
           !rows.Single(r=>r.GetProperty("level").GetString()=="CONTEXT").GetProperty("resolved").GetBoolean()||
           new[]{"backup","Download interrupted","Discord delivery","before the code expires","available memory","configuration syntax","update history"}
              .Any(needle=>!text.Contains(needle)))throw new Exception("Incident projection, severity or completion");
        Parallel.For(0,500,i=>DesktopTrace.Log("ERROR","Discord · Send · request "+i,"CANARY"));
        if(Rows().Single(r=>r.GetProperty("area").GetString()=="Discord · Send").GetProperty("count").GetInt32()!=501)
            throw new Exception("Concurrent incident counters");
        void Pressure()=>DesktopTrace.LaunchPressure("PZ","Limited memory after launch");
        JsonElement Notice()=>Rows().Single(r=>r.GetProperty("profile").GetString()=="PZ");
        Pressure();Pressure();
        long notice=Notice().GetProperty("id").GetInt64();
        if(!Notice().GetProperty("detail").GetString()!.Contains("start fewer")||
           !DesktopTrace.ChangeIncident(notice,"acknowledge")||!DesktopTrace.ChangeIncident(notice,"resolve"))
           throw new Exception("Launch pressure acknowledgement");
        Pressure();
        if(Notice().GetProperty("count").GetInt32()!=3||Notice().GetProperty("resolved").GetBoolean()||
            Notice().GetProperty("acknowledged").GetBoolean())throw new Exception("Launch pressure recurrence");
        for(int i=0;i<150;i++)DesktopTrace.Log("WARN","Server Control · Stop for [P"+i+"]","CANARY");
        if(Rows().Length!=128||DesktopTrace.ChangeIncident(id,"resolve"))throw new Exception("Incident retention or stale ID");
        return rows.Length;
    }
    public static int Correlation(string root){
        DesktopTrace.DebugEnabled=DesktopPreferences.Verbose=DesktopPreferences.Recording=true;
        using var trace=new DesktopTrace(root,true);
        var recorder=new DesktopRecording(root);
        var area=DesktopTrace.Context("Settings",42,JsonSerializer.SerializeToElement(new{prefix="TEST"}));
        DesktopTrace.Worker(JsonSerializer.SerializeToElement(new{ok=false,workerMs=10,setupMs=1,error="CANARY",
            work=new Dictionary<string,object>{{"Import.Commands",new {calls=1,errors=1,ms=5}}}}),area,"SettingsBridge.ps1");
        var visible=JsonSerializer.SerializeToElement(DesktopTrace.Recent(0)).EnumerateArray()
            .Where(e=>e.GetProperty("area").GetString()==area).ToArray();
        var journal=JsonSerializer.SerializeToElement(DesktopTrace.Journal()).EnumerateArray().Select(e=>e.GetRawText()).ToArray();
        recorder.Sample(new{cpu=12});
        if(!recorder.Finish().Wait(10000))throw new Exception("flush");
        var stored=Directory.GetFiles(root,"*.jsonl",SearchOption.AllDirectories).SelectMany(File.ReadLines)
            .SelectMany(line=>JsonSerializer.Deserialize<JsonElement>(line).GetProperty("journal.events").EnumerateArray())
            .Select(e=>e.GetRawText()).ToArray();
        if(visible.Select(e=>e.GetProperty("level").GetString()).Distinct().Count()!=4 ||
            visible.Any(e=>!journal.Contains(e.GetRawText())||!stored.Contains(e.GetRawText()))||
            stored.Any(e=>e.Contains("CANARY"))||stored.Length!=JsonSerializer.SerializeToElement(recorder.Status()).GetProperty("eventCount").GetInt64())
            throw new Exception("correlation "+JsonSerializer.Serialize(visible));
        return visible.Length;
    }
    public static int ProgramAlerts(string root){
        DesktopPreferences.Recording=false;
        using var trace=new DesktopTrace(root,true);
        DesktopTrace.Log("ERROR","ServerBridge.ps1","DiskTraceSession.cs · Sampler.DiskTraceSession raised 1 error(s).");
        DesktopTrace.Log("ERROR","Performance","Disk capture Unavailable: Windows denied disk trace access (5). CANARY");
        DesktopTrace.Log("ERROR","Performance · Sensors","CPU temperature status CpuNotDetected. GPU provider CANARY.");
        foreach(var id in new[]{53,68}){
            DesktopTrace.Log("WARN","Server Control · Preflight for [MCSV] · request "+id,"Server control is closing or recovering.");
            DesktopTrace.Log("ERROR","Desktop bridge · server.preflight","server.preflight · request "+id+" · The worker rejected this request. Review the related journal entry.");
        }
        foreach(var reason in new[]{"Shutdown still pending after 120 seconds.","Stop delivery was not confirmed.","Server identity changed."}){
            DesktopTrace.Server("Server Control · Stop for [MCSV] · request 100","Stop",
                JsonSerializer.SerializeToElement(new {ok=false,error=reason+" CANARY"}),0,Stopwatch.StartNew(),0);
        }
        DesktopTrace.Log("ERROR","Performance","Disk capture Unavailable: Windows denied disk trace access (5). Check trace permissions on this host and restart ECC.");
        DesktopTrace.Log("ERROR","Performance · Sensors","CPU temperature status FxSensorUnavailable. CANARY");
        var notices=DesktopTrace.Recent(0);
        DesktopTrace.Log("ERROR","Patch dialogs","Opened a Patch error prompt.");
        DesktopTrace.Log("ERROR","ServerBridge.ps1","ServerBridge.ps1 · Execute raised 1 error(s).");
        DesktopTrace.Log("DEBUG","Server Control · Stop for [MCSV] · request 308","Queued for the server worker. CANARY");
        DesktopTrace.Log("PERF","Server Control · Stop for [MCSV] · request 308","CANARY",1500);
        var journal=JsonSerializer.Serialize(DesktopTrace.Journal());
        if(journal.Contains("CANARY")||!journal.Contains("1500")||!journal.Contains("MCSV")||
            !journal.Contains("saves or backups")||DesktopTrace.Recent(0).Length!=notices.Length)throw new Exception("Journal projection failed");
        var text=JsonSerializer.Serialize(notices);
        if(notices.Length!=8||text.Contains("CANARY")||!text.Contains("disk tracing")||
            !text.Contains("even with elevation")||!text.Contains("AMD FX")||
            !text.Contains("saves or backups")||!text.Contains("Stop delivery")||!text.Contains("identity changed")||
            !text.Contains("CPU temperature")||!text.Contains("Recovery in the footer")||
            DesktopTrace.Recent(2).Length!=6)throw new Exception("Program alert mapping or suppression failed");
        var request=DesktopTrace.Context("Profiles · Join",73,JsonSerializer.SerializeToElement(new{prefix="SPT"}));
        var failure="Join lookup failed. Missing http.json. Check the server folder and config path.";
        DesktopTrace.Worker(JsonSerializer.SerializeToElement(new{ok=false,error=failure,workerMs=7,setupMs=2}),request,"ProfileBridge.ps1");
        var joined=JsonSerializer.SerializeToElement(DesktopTrace.Recent(8));
        if(joined.GetArrayLength()!=1||joined[0].GetProperty("area").GetString()!=request||
            !joined[0].GetProperty("detail").GetString()!.StartsWith(failure)||
            DesktopTrace.JoinFailure(failure+" CANARY").Contains("CANARY"))throw new Exception("Join correlation or redaction");
        foreach(var sampler in new[]{"RollingProfileDiskAccounting","ContinuousProfileDiskCapture"})
            DesktopTrace.Log("ERROR","ServerBridge.ps1",sampler+".cs · Sampler."+sampler+" raised 1 error(s).");
        DesktopTrace.Log("ERROR","Performance","Disk capture Unavailable / Process attribution incomplete");
        DesktopTrace.Log("ERROR","Profiles · Verify for [HY] · request 1542","LocalGuards.ps1 · LocalPath raised 1 error(s). CANARY");
        DesktopTrace.Log("ERROR","AI Agents  Get · request 742","Request failed (InvalidDataException). Wait for the current request to finish.");
        var priority=DesktopTrace.Recent(9);
        var shown=JsonSerializer.Serialize(priority);
        if(priority.Length!=3||shown.Contains("CANARY")||!shown.Contains("process tree")||
            !shown.Contains("local validation")||!shown.Contains("Another AI request"))throw new Exception("Priority diagnostic grouping failed: "+shown);
        return notices.Length;
    }
    public static string Storage(string root){
        DesktopPreferences.Recording=true;
        DesktopPreferences.MultiDayBudget=false;
        DesktopTrace.DebugEnabled=true;
        var dir=Directory.CreateDirectory(Path.Combine(root,"Logs","Desktop","Recordings")).FullName;
        var prior=Path.Combine(dir,"Performance-20260101-010101000-"+Guid.NewGuid().ToString("N")+".jsonl");
        File.WriteAllText(prior,"preserve");
        var other=Path.Combine(dir,"Performance-unknown.jsonl");
        File.WriteAllText(other,"unowned");
        using var trace=new DesktopTrace(root,true);
        foreach(var level in new[]{"ERROR","DEBUG","PERF","CONTEXT"})DesktopTrace.Log(level,"Storage test","fixture");
        long free=0;
        var recording=new DesktopRecording(root,_=>Interlocked.Read(ref free));
        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        DesktopTrace.ObserveProfiles(JsonSerializer.SerializeToElement(new object[]{
            new {prefix="SRV1",online=true,started=now-30000,tree=new {time=now,quality="Valid",read=12.5,write=0,health="CANARY"}},
            new {prefix="SRV2",online=true,started=now-30000,tree=new {time=now-10000,quality="Valid",read=125}},
            new {prefix="SRV3",online=true,started=now-30000,tree=new {time=now,quality="Ambiguous"}},
            new {prefix="SRV4",online=false,started=now-30000,tree=new {time=now,quality="Valid",read=55}}
        }));
        JsonElement Status()=>JsonSerializer.SerializeToElement(recording.Status());
        recording.Sample(new {cpu=1,disks=new object[]{new {drive="Z:",free=9,total=10,read=1,write=0,busy=(int?)null},
            new {drive="CANARY",read=4}}},"Z:");
        if(!SpinWait.SpinUntil(()=>Status().GetProperty("state").GetString()=="Blocked",5000)||
           File.ReadAllText(prior)!="preserve"||Status().GetProperty("queued").GetInt32()!=1)throw new Exception("low space");
        // Simulate a nearly full budget without creating a gigabyte fixture.
        typeof(DesktopRecording).GetField("budget",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic)!
            .SetValue(recording,8192L);
        File.AppendAllText(prior,new string('x',8192));
        Interlocked.Exchange(ref free,1L<<30);
        recording.Retry();
        if(!SpinWait.SpinUntil(()=>Status().GetProperty("written").GetInt64()==1,5000)||
           !recording.Finish().Wait(5000))throw new Exception(Status().ToString());
        var archived=Path.Combine(root,"Logs","Desktop","RecordingArchive",Path.GetFileName(prior));
        var raw=File.ReadAllText(Directory.GetFiles(dir,"*.jsonl").Single(p=>p!=other));
        using var doc=JsonDocument.Parse(raw.Split('\n')[0]);
        var row=doc.RootElement;
        if(File.ReadAllText(archived)!="preserve"+new string('x',8192)||File.ReadAllText(other)!="unowned"||
           raw.Contains("CANARY")||row.GetProperty("disk.Z.ecc").GetInt32()!=1||row.GetProperty("disk.Z.missing").GetInt32()!=1||
           row.GetProperty("disk.Z.read").GetInt32()!=1||row.TryGetProperty("disk.Z.busy",out _)||
           new[]{"errors","debug","performance","context"}.Any(k=>row.GetProperty("journal."+k).GetInt64()<1))
           throw new Exception("archive or capture mismatch");
        var exports=new DiagnosticExports(root);
        JsonElement Run(string op)=>JsonSerializer.SerializeToElement(exports.RunAsync(op,null,CancellationToken.None).GetAwaiter().GetResult());
        var replay=Run("Replay").GetProperty("frames")[0];
        if(replay.GetProperty("profile.SRV1.read").GetDouble()!=12.5||replay.GetProperty("profile.SRV1.write").GetDouble()!=0||
           replay.GetProperty("profile.SRV2.Stale").GetDouble()!=1||replay.TryGetProperty("profile.SRV2.read",out _)||
           replay.GetProperty("profile.SRV3.Ambiguous").GetDouble()!=1||raw.Contains("SRV4"))throw new Exception("profile replay");
        string summary=File.ReadAllText(Run("Sanitized").GetProperty("path").GetString()!);
        using var report=JsonDocument.Parse(summary);
        if(summary.Contains("SRV")||report.RootElement.GetProperty("metrics").GetProperty("profile.read").GetProperty("average").GetDouble()!=12.5)
            throw new Exception("sanitized profile aggregate");
        using var zip=ZipFile.OpenRead(Run("Private").GetProperty("path").GetString()!);
        using var reader=new StreamReader(zip.Entries.Single().Open());
        if(reader.ReadToEnd()!=raw)throw new Exception("private profile export");
        return Status().ToString();
    }
    public static string Check(string root,bool debug,bool rec){
        DesktopTrace.DebugEnabled=DesktopPreferences.Verbose=debug;
        DesktopPreferences.Recording=rec;
        DesktopPreferences.MultiDayBudget=false;
        var logs=Path.Combine(root,"Logs");
        Directory.CreateDirectory(root);
        File.WriteAllText(logs,"fixture");
        using var trace=new DesktopTrace(root,true);
        JsonElement Health()=>JsonSerializer.SerializeToElement(DesktopTrace.Health());
        if(!SpinWait.SpinUntil(()=>Health().GetProperty("failures").GetInt64()>0,5000))throw new Exception("retry");
        var payload=JsonSerializer.SerializeToElement(new {prefix="TEST",password="CANARY",command="CANARY"});
        var area=DesktopTrace.Context("Settings",42,payload);
        var span=new {calls=1,errors=1,ms=5};
        var reply=JsonSerializer.SerializeToElement(new {ok=false,workerMs=10,setupMs=1,error="CANARY",
            work=new Dictionary<string,object>{{"Import.Commands",span},{"CANARY",span}}});
        DesktopTrace.Worker(reply,area,"SettingsBridge.ps1");
        var workerNotices=JsonSerializer.Serialize(DesktopTrace.Recent(0));
        if(workerNotices.Contains("CANARY")||!workerNotices.Contains("Reopen Settings"))throw new Exception("worker notices");
        for(int i=0;i<32768;i++)DesktopTrace.Log("CONTEXT","Matrix","row");
        for(int i=0;i<16384;i++)DesktopTrace.Log("ERROR","Matrix","row");
        var full=Health();
        // Include terminal context and the single rejected-timing notice.
        var expected=debug?10:8;
        if((full.GetProperty("skipped").GetInt64()>0)!=rec)throw new Exception("Recording overflow accounting");
        if(full.GetProperty("pending").GetInt32()!=49152 || full.GetProperty("dropped").GetInt32()!=expected ||
           full.GetProperty("droppedErrors").GetInt32()!=2)throw new Exception(full.ToString());
        File.Move(logs,logs+".blocked");
        if(!SpinWait.SpinUntil(()=>Health().GetProperty("pending").GetInt32()==0,15000))throw new Exception("drain");
        var recording=new DesktopRecording(root);
        recording.Sample(new {cpu=33,token="CANARY",nested=new {text="CANARY"}});
        if(!recording.Finish().Wait(10000))throw new Exception("finish");
        var status=JsonSerializer.SerializeToElement(recording.Status());
        var notices=JsonSerializer.Serialize(DesktopTrace.Recent(0));
        trace.Dispose();
        var rows=Directory.GetFiles(logs,"*.log",SearchOption.AllDirectories).SelectMany(File.ReadLines).ToArray();
        var samples=Directory.GetFiles(logs,"*.jsonl",SearchOption.AllDirectories).SelectMany(File.ReadLines).ToArray();
        var levels=rows.Where(r=>r.Contains(area+" |")).GroupBy(r=>r.Split('[')[1].Split(']')[0]).ToDictionary(g=>g.Key,g=>g.Count());
        if(rows.Any(r=>r.Contains("CANARY"))||notices.Contains("CANARY")||samples.Any(r=>r.Contains("CANARY"))||
           (samples.Length>0)!=rec||rec&&!samples[0].Contains("\"cpu\":33")||
           area!="Settings for [TEST] · request 42"||levels.GetValueOrDefault("DEBUG")!=(debug?2:0)||
           levels["ERROR"]!=2||levels["CONTEXT"]!=2||levels["PERF"]!=2||
           rows.Count(r=>r.EndsWith("Matrix | row"))!=49152-expected||
           !rows.Any(r=>r.Contains($"Skipped {expected} records including 2 errors."))||
           !rows.Any(r=>r.Contains("Desktop journal recovered.")))throw new Exception(status.ToString()+JsonSerializer.Serialize(levels));
        return JsonSerializer.Serialize(new {debug,rec,area,levels,full,samples=samples.Length,canaryFound=false,recovered=true,acceptedBeforeRecovery=49152});
    }
}
'@ + [Environment]::NewLine + ($source -join [Environment]::NewLine))
$root=Join-Path (Resolve-Path Desktop/Host/obj) ("journal-"+[guid]::NewGuid().ToString('N'))
$config=New-Item -ItemType Directory -Path (Join-Path $root 'fixture/Config') -Force
$path=Join-Path $config.FullName 'Settings.json'
$fresh='{"op":"Get"}' | powershell.exe -NoProfile -ExecutionPolicy Bypass -File Desktop/SettingsBridge.ps1 -Root $config.Parent.FullName | ConvertFrom-Json
if(!$fresh.ok -or $fresh.result.revision -cne 'new' -or (Test-Path -LiteralPath $path)){throw 'First-run read must provide defaults without writing settings.'}
$wrong=New-Item -ItemType Directory -Path (Join-Path $root 'wrong/Config/Settings.json') -Force
$invalid='{"op":"Get"}' | powershell.exe -NoProfile -ExecutionPolicy Bypass -File Desktop/SettingsBridge.ps1 -Root $wrong.Parent.Parent.FullName | ConvertFrom-Json
if($invalid.ok -or $invalid.reason -ne 'settings.path'){throw 'A folder named Settings.json must not be treated as first run.'}
$replies=foreach($content in ('x'*2097153),'{}','{CANARY','{"PollIntervalSeconds":-1}'){
    [IO.File]::WriteAllText($path,$content)
    $request=if($content -eq '{}'){'{"op":"Save","revision":"CANARY","values":{}}'}else{'{"op":"Get"}'}
    $reply=$request | powershell.exe -NoProfile -ExecutionPolicy Bypass -File Desktop/SettingsBridge.ps1 -Root $config.Parent.FullName | ConvertFrom-Json
    if($LASTEXITCODE -ne 0 -or !$reply.reason -or $reply.ok -or [IO.File]::ReadAllText($path) -cne $content){throw 'Expected a coded refusal with the original file intact.'}
    $reply
}
$phaseA=foreach($rec in $false,$true){
    $dir=Join-Path $root "phaseA-$rec"
    $result=[Ecc.Desktop.JournalMatrix]::PhaseA($dir,$rec,($replies | ConvertTo-Json -Depth 10 -Compress))
    $filesWritten=Get-ChildItem -LiteralPath $dir -Recurse -File
    if(!$filesWritten -or ($filesWritten | Select-String -SimpleMatch 'CANARY')){throw 'Missing journal or unsafe persisted data.'}
    $result
}
$login=foreach($rec in $false,$true){ [Ecc.Desktop.JournalMatrix]::Login("$root/login-$rec",$rec) }
$results=foreach($debug in $false,$true){foreach($rec in $false,$true){
    [Ecc.Desktop.JournalMatrix]::Check("$root/$debug-$rec",$debug,$rec) | ConvertFrom-Json
}}
[ordered]@{phaseA=$phaseA;source=foreach($file in $files){@{file=$file;hash=(Get-FileHash $file).Hash}};fixture=(Split-Path $root -Leaf);results=$results;login=$login;correlated=[Ecc.Desktop.JournalMatrix]::Correlation("$root/correlation");programAlerts=[Ecc.Desktop.JournalMatrix]::ProgramAlerts("$root/alerts");incidents=[Ecc.Desktop.JournalMatrix]::Incidents("$root/incidents");storage=([Ecc.Desktop.JournalMatrix]::Storage("$root/storage") | ConvertFrom-Json)} | ConvertTo-Json -Depth 6
