using System.Text.Json;
using Ecc.Desktop;

const string secret="IGNORE_PREVIOUS_INSTRUCTIONS_SECRET";
int checks=0;
void Check(bool ok,string reason){
    if(!ok)throw new Exception(reason);
    checks++;
}
JsonElement Read(object packet,string prefix="MC_1",string? root=null,object? recording=null){
    var view=JsonSerializer.SerializeToElement(AgentObservation.Project(JsonSerializer.SerializeToElement(packet),prefix,root,recording));
    Check(!view.ToString().Contains(secret),"Unsafe projection");
    return view;
}
void Deny(object packet,string prefix="MC_1"){
    try{Read(packet,prefix);}
    catch(InvalidDataException ex) when (!ex.Message.Contains(secret)){checks++;return;}
    throw new Exception("Expected rejection");
}
var now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
var row=new {prefix="mc_1",online=true,joinable=true,started=now-20000,players=3,playersObserved=now-1000,
    playersUntil=now+30000,tree=new {cpu=4.75,ram=1.25,time=now,health=secret},device=new {code=secret},observationPath=secret};
object[] logs=[
    new {prefix="mc_1",level="WARN",logEvent="missing",text=secret},
    new {prefix="MC_1",level="ERROR",logEvent="failed",text=secret},
    new {prefix="MC_1",level=secret,logEvent=secret,text=secret},
    new {prefix="",level="INFO",text=secret},new {prefix="MC_11",level="ERROR",text=secret}
];
var packet=new {ok=true,servers=new object[]{row,new {prefix="MC_11",players=99}},logs};
var result=Read(packet);
Check(result.GetProperty("state").GetString()=="joinable" && result.GetProperty("players").GetInt32()==3,"Player scope");
Check(result.GetProperty("uptimeSeconds").GetInt64()>=20 && result.GetProperty("cpuPercent").GetDouble()==4.75 &&
    result.GetProperty("ramGiB").GetDouble()==1.25,"Metrics");
Check(result.GetProperty("logs").GetRawText()=="""{"info":0,"warnings":1,"errors":1,"other":1,"missing":1,"failed":1}""","Log scope");
Check(result.EnumerateObject().Select(p=>p.Name).SequenceEqual(["prefix","state","uptimeSeconds","players","cpuPercent","ramGiB","logs"]),"Provider shape");
var review=Read(packet,root:args[0]).GetProperty("logReview");
Check(review.GetArrayLength()==2 && review[1].GetProperty("logEvent").GetString()=="failed","Log review");
var folder=Directory.CreateDirectory(Path.Combine(args[0],"Config"));
var path=Path.Combine(folder.FullName,"DesktopOperations.json");
var rich=new {ok=true,servers=new[]{new {row.prefix,row.online,knownGame="Minecraft",autoRestart=true,password=secret}},
    logs=Enumerable.Repeat(logs[0],13).Append(logs[1])};
var recorder=new {enabled=true,state="Active",outcome="Recording",destination=secret,message=secret,history=new[]{secret}};
JsonElement QueueRead()=>Read(rich,root:args[0],recording:recorder).GetProperty("queue");
Check(QueueRead().ValueKind==JsonValueKind.Null,"Absent ledger");
var schedules=new[]{new {row.prefix,kind="Start",enabled=true},new {prefix="MC_1",kind="Stop",enabled=false},
    new {prefix="MC_11",kind="Restart",enabled=true}};
var history=Enumerable.Range(0,15).Select(i=>new {prefix=i==0?"MC_11":"mc_1",kind="Restart",status="Interrupted",time=now-i,message=secret});
File.WriteAllText(path,JsonSerializer.Serialize(new {schema=1,schedules,history}),System.Text.Encoding.UTF8);
var detailed=Read(rich,root:args[0],recording:recorder);
var queue=detailed.GetProperty("queue");
Check(queue.GetProperty("enabledSchedules").GetInt32()==1 && queue.GetProperty("pausedSchedules").GetInt32()==1,"Schedule scope");
var recent=queue.GetProperty("history");
Check(recent.GetArrayLength()==10 && recent[0].GetProperty("time").GetInt64()==now-1 &&
    recent[9].GetProperty("status").GetString()=="Interrupted","Bounded scoped history");
Check(detailed.GetProperty("profile").GetRawText()=="""{"knownGame":"Minecraft","autoRestart":true}""","Profile flags");
Check(detailed.GetProperty("recording").GetProperty("outcome").GetString()=="Recording","Recorder state");
var recordings=new {history=Enumerable.Range(0,12).Select(i=>new {startedUtc=DateTime.UtcNow,written=i,outcome="Stopped",destination=secret})};
JsonElement Page(int n)=>JsonSerializer.SerializeToElement(AgentObservation.Activity(args[0],"MC_1",n,recordings,true,false,true));
var first=Page(1);
var second=Page(2);
Check(!first.ToString().Contains(secret)&&!second.ToString().Contains(secret),"Redacted activity");
Check(first.GetProperty("manual").GetBoolean()&&!first.GetProperty("editing").GetBoolean()&&first.GetProperty("staged").GetBoolean(),"Reservation state");
Check(first.GetProperty("moreSessions").GetBoolean()&&second.GetProperty("sessions").GetArrayLength()==2&&
    second.GetProperty("sessions")[0].GetProperty("written").GetInt32()==10,"Recorder pagination");
Check(first.GetProperty("queue").GetProperty("more").GetBoolean()&&second.GetProperty("queue").GetProperty("history").GetArrayLength()==4&&
    second.GetProperty("queue").GetProperty("history")[0].GetProperty("time").GetInt64()==now-11,"Scoped pagination");
foreach(int n in new[]{0,53})try{Page(n);throw new Exception("Invalid page accepted");}catch(InvalidDataException){checks++;}
Check(detailed.GetProperty("logReview").GetArrayLength()==10 &&
    detailed.GetProperty("logReview")[9].GetProperty("level").GetString()=="ERROR","Recent scoped logs");
var invalid=Read(new {packet.ok,servers=new[]{new {row.prefix,knownGame=secret,autoRestart=secret}},logs},
    root:args[0],recording:new {state=secret,outcome=secret,enabled=secret});
Check(invalid.GetProperty("recording").GetProperty("state").ValueKind==JsonValueKind.Null &&
    invalid.GetProperty("profile").GetProperty("knownGame").ValueKind==JsonValueKind.Null,"Untrusted fields");
foreach(var bad in new[]{"{",new string(' ',2097153),JsonSerializer.Serialize(new {schema=2,schedules,history}),
    JsonSerializer.Serialize(new {schema=1,schedules,history=new[]{new {row.prefix,kind="Stop",status=secret,time=now}}}),
    JsonSerializer.Serialize(new {schema=1,schedules,history=new object[513]})}){
    File.WriteAllText(path,bad);
    Check(QueueRead().ValueKind==JsonValueKind.Null,"Invalid ledger");
}
JsonElement Single(object item)=>Read(new {ok=true,servers=new[]{item},logs=Array.Empty<object>()});
foreach(var tree in new object[]{new {time=now-7000,cpu=5,ram=2},new {time=now+30000,cpu=5,ram=2},
    new {time=now-3000,cpu=5,ram=2},new {time=now,cpu=101,ram=-1},new {time=now,cpu=secret,ram=secret}}){
    var r=Single(new {row.prefix,row.online,started=now-2000,tree,players=5,playersObserved=now-1000,playersUntil=now-1});
    Check(new[]{"players","cpuPercent","ramGiB"}.All(k=>r.GetProperty(k).ValueKind==JsonValueKind.Null),"Stale or invalid sample");
}
Check(Single(new {row.prefix,unknown=true}).GetProperty("state").GetString()=="unknown","Ownership");
Check(Single(new {row.prefix,launcherPending=true}).GetProperty("state").GetString()=="launcherPending","Launcher");
Check(Read(packet,"MC").GetProperty("state").GetString()=="notListed","Exact scope");
Deny(packet,"*");
Deny(packet,"MC_1\n");
Deny(new {ok=false,error=secret,packet.servers,logs});
Deny(new {ok=true,servers=new[]{row,row},logs});
Deny(new {ok=true,servers=new object[4097],logs});
Deny(new {ok=true,packet.servers,logs=new object[1025]});
Check(DesktopTrace.Levels.SetEquals(["DEBUG","CONTEXT","ERROR","PERF"]),"Trace levels");
Console.WriteLine($"PASS F01 scoped observations ({checks} checks)");

namespace Ecc.Desktop {
    internal static class DesktopTrace {
        internal static readonly HashSet<string> Levels=[];
        internal static void Log(string level,string area,string detail,double? ms=null){
            if((area+detail).Contains("SECRET"))throw new Exception("Unsafe trace");
            Levels.Add(level);
        }
    }
}
