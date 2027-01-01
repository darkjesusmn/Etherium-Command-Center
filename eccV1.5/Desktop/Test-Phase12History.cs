using System.Text.Json;
using Ecc.Desktop;

static void Check(bool value,string label){if(!value)throw new Exception(label);}
long start=DateTimeOffset.Parse("2026-02-01T00:00:00Z").ToUnixTimeMilliseconds(),now=start;
var rev=new string('A',64);
var next=new string('B',64);
var history=new PerformanceHistory(args[0],()=>now);
void Host(double? cpu,double? ram,double free)=>history.Sample(JsonSerializer.SerializeToElement(new {
    cpu,ram,ramTotal=32,cpuTemp=53,gpuTemp=58,disks=new[]{new{drive="C:",free,total=200,read=4,write=2}}
}),"C:");
void Profile(string revision,long stamp,int players=3,bool fresh=true,bool unknown=false){
    history.Observe(JsonSerializer.SerializeToElement(new {servers=new[]{new{
        prefix="P1",profileRevision=revision,online=true,unknown,pid=300,started=start,players,
        playersObserved=start,playersUntil=fresh?now+1000:now,
        tree=new{time=stamp,cpu=12,ram=2.25,read=1,write=8,quality="Unavailable"},password="exclude-this"
    }}}));
}
Host(0,10,90);Profile(rev,now);
now+=3000;
Host(30,9,87);Profile(rev,start,88,false);
now+=2000;
Profile(rev,now,5);
now+=180000;
Host(null,null,80);Profile(rev,now-6000,99,false);
now+=3000;
Profile(rev,now,100,true,true);
now+=60000;
history.Observe(JsonSerializer.SerializeToElement(new{servers=Array.Empty<object>(),notices=new[]{
    new{prefix="P1",level="WARN",text="An owned server exited unexpectedly. Automatic restart in 10 seconds."},
    new{prefix="P1",level="WARN",text="Restart failed. Automatic restart in 15 seconds."}
}}));
now+=60000;
Profile(next,now);
await history.Finish();
var view=history.Query("","hour");
Check(view.warning==null&&view.points.Length==60&&view.stepMs==60000,"storage");
var first=view.points[^6]!;
Check(first is {cpu:30,ram:10,gpuTemp:58,cpuTemp:53,samples:2,diskGrowthGiB:3,pairedSamples:2},"host peaks");
Check(view.points[^5]==null&&view.points[^4]==null&&view.points[^3] is {gap:true,cpu:null,ram:null,diskGrowthGiB:null},"host gaps");
var p=history.Query("p1","hour").points;
Check(p[^6] is {players:5,uptimeSec:5,pairedSamples:2,cpu:12,ram:2.25,write:8,read:1,cpuTemp:null,diskGrowthGiB:null},"profile peaks");
Check(p[^3] is {samples:1,players:null,ram:null,cpu:null,gap:true},"expired roster/stale tree/unknown ownership");
Check(p[^2] is {crashes:1,samples:0}&&p[^1]!.markers.Contains("Profile changed"),"markers");
Check(history.Query("P1","hour",next).points.Count(x=>x!=null)==1&&
    history.Query("P1","day",next).points.All(x=>x==null),"revision isolation");
foreach(var (name,size) in new[]{("day",96),("week",168),("month",120)}){
    var bins=history.Query("P1",name).points;
    Check(bins.Length==size&&bins[^1] is {crashes:1,pairedSamples:3,players:5,gap:true},name);
}
string file=Path.Combine(args[0],"Logs","Desktop","PerformanceHistory","rollups-v1.json");
Check(!File.ReadAllText(file).Contains("exclude-this"),"privacy");
history=new PerformanceHistory(args[0],()=>now);
await history.Finish();
Check(history.Query("P1","hour").points[^2]?.crashes==1,"resume");
now+=31L*86400000;
history=new PerformanceHistory(args[0],()=>now);
Host(11,12,80);
await history.Finish();
Check(history.Query("P1","month").points.All(x=>x==null)&&history.Query("","month").points[^1]?.cpu==11,"expiry");
Check(!File.ReadAllText(file).Contains(rev),"inactive profile removed from disk");
history=new PerformanceHistory(args[0],()=>now);
history.Observe(JsonSerializer.SerializeToElement(new{servers=Enumerable.Range(1,65).Select(i=>new{
    prefix="P"+i,profileRevision=rev,pid=11,online=true,started=now,tree=new{time=now,cpu=3,ram=7}
})}));
await history.Finish();
Check(history.Query("P64","hour").points[^1]?.cpu==3&&history.Query("P65","hour").points[^1]==null&&
    history.Query("P65","hour").warning!=null,"profile capacity");
File.WriteAllText(file,"broken");
history=new PerformanceHistory(args[0],()=>now);
Host(1,2,89);
await history.Finish();
Check(history.Query("","hour").warning!=null&&history.CurrentHost is {ram:2,cpu:1,ramTotal:32}&&File.ReadAllText(file)=="broken","damaged checkpoint preserved");
Console.WriteLine("PASS H05 production timeline, peaks, gaps, revision isolation, crash markers, expiry and checkpoint recovery");

// Fill every ring on all 65 timelines, first writing data that has to roll
// out of the window. Use actual fractional metrics rather than short integers.
string scale=Directory.CreateDirectory(Path.Combine(args[0],"scale")).FullName;
var windows=new[]{("hour",60000,60),("day",900000,96),("week",3600000,168),("month",21600000,120)};
long end=start+40L*86400000;
var ticks=windows.SelectMany(w=>Enumerable.Range(0,w.Item3+2).Select(i=>end-(long)w.Item2*i))
    .Distinct().Order().ToArray();
history=new PerformanceHistory(scale,()=>now);
int batch=0;
foreach(long tick in ticks){
    now=tick;
    history.Observe(JsonSerializer.SerializeToElement(new{servers=Enumerable.Range(1,64).Select(i=>new{
        prefix="P"+i,profileRevision=rev,pid=100+i,online=true,started=start,players=i,
        playersObserved=now,playersUntil=now+20000,
        tree=new{time=now,cpu=now<end-30L*86400000?99:i/Math.PI,ram=i/Math.E,read=i/Math.Sqrt(2),write=i/Math.Sqrt(3)}
    })}));
    Host(8.23,12.14,99.34);
    // A host sentinel behind each batch confirms consumption by the real
    // asynchronous worker without changing production queue/drop semantics.
    if(++batch%20==0)Check(SpinWait.SpinUntil(()=>history.CurrentHost?.time==tick,5000),"worker drain");
}
await history.Finish();
var checkpoint=Path.Combine(scale,"Logs","Desktop","PerformanceHistory","rollups-v1.json");
long bytes=new FileInfo(checkpoint).Length;
Check(bytes is >0 and <=16*1024*1024&&!File.Exists(checkpoint+".tmp"),"checkpoint bound");
history=new PerformanceHistory(scale,()=>now);
await history.Finish();
Check(history.CurrentHost==null,"saved history cannot be used as current host load");
foreach(var (name,step,count) in windows){
    for(int i=0;i<=64;i++){
        var restored=history.Query(i==0?"":"P"+i,name,i==0?null:rev);
        Check(restored.warning==null&&restored.points.Length==count,"clean restore");
        for(int j=0;j<count;j++){
            var item=restored.points[j];
            Check(item!=null&&item.time==end-(long)(count-1-j)*step&&item.cpu==(i==0?8.23:i/Math.PI),
                "rollover retained a stale peak or lost a bin");
        }
    }
}
Console.WriteLine($"PASS H05 all 28,860 bins restored across 65 timelines, {bytes:N0} checkpoint bytes");

// Known launches. P1 has independent CPU-only and RAM-only peaks in earlier
// hours. These must still affect pressure after ten valid pairs are observed.
string plan=Directory.CreateDirectory(Path.Combine(args[0],"planning")).FullName;
history=new PerformanceHistory(plan,()=>now);
object Target(string key,string revision)=>new {prefix=key,revision};
ResourcePlanning.Estimate Estimate(params object[] targets)=>(ResourcePlanning.Estimate)
    ResourcePlanning.Read(history,"Capacity",JsonSerializer.SerializeToElement(new{targets}),now);
object Server(string key,double? cpu,double? ram,long stamp)=>new {
    prefix=key,online=true,started=start,pid=314,profileRevision=rev,
    tree=new {time=stamp,cpu,ram,quality="Unavailable"}
};
void Observe(params object[] rows)=>history.Observe(JsonSerializer.SerializeToElement(new {servers=rows}));
Observe(Server("P1",44,null,now));
now+=3600000;
Observe(Server("P1",null,7.5,now));
now+=3600000;
for(int i=0;i<10;i++){
    now+=3000;
    Observe(Server("P1",10,2,now-500),Server("P2",20,5,now),Server("P3",5,1,i==9?now-6000:now));
}
now+=100;
Observe(Server("P1",99,99,now-6000),Server("P2",99,99,now+1),Server("P3",6,2,now-3100));
Host(30,22,30);
await history.Finish();
object one=Target("P1",rev),two=Target("P2",rev),three=Target("P3",rev);
Check(Estimate(one) is {cpu:44,ram:7.5,warning:true,confidence:"Low",samples:10} result&&
    result.detail.Contains("74% CPU")&&result.detail.Contains("29.5 of 32 GiB")&&result.lastMs==now-600,
    "independent peak pressure, measured timestamp");
Check(Estimate(two) is {cpu:20,ram:5,warning:false,samples:10},"known safe launch");
Check(Estimate(one,two) is {cpu:64,ram:12.5,warning:true,samples:20} group&&
    group.detail.Contains("94% CPU")&&group.detail.Contains("Short by 2.5 GiB"),"combined estimate");
Check(Estimate(three) is {confidence:"Insufficient",samples:9}&&Estimate(one,three).ram==null&&
    Estimate(Target("P1",next)).cpu==null,"stale, duplicate, mixed or wrong revision");
bool refused=false;
try{Estimate(one,Target("p1",rev));}catch(InvalidDataException){refused=true;}
Check(refused,"duplicate target admitted");
var weekly=history.Query("P2","week",rev);
var current=history.CurrentHost!;
foreach(var invalid in new HostReading?[]{null,current with {time=now-5001},current with {time=now+1},
        current with {cpu=null},current with {ram=33},current with {ramTotal=null}})
    Check(ResourcePlanning.Project([weekly],invalid,now).confidence=="Insufficient","stale or missing host");
Check(ResourcePlanning.Project([weekly],current with{cpu=70,ram=1},now) is {warning:true,headline:"High CPU demand after launch"},
    "CPU threshold");
var anchor=weekly.points[^1]!;
string Confidence(int complete,int partial){
    var bins=Enumerable.Range(0,complete+partial).Select(i=>anchor with {
        time=anchor.time-i*3600000L,lastMs=anchor.lastMs-i*3600000L,pairedLastMs=anchor.pairedLastMs-i*3600000L,
        samples=100,pairedSamples=100,gap=i>=complete
    }).ToArray();
    return ResourcePlanning.Project([weekly with{points=bins}],current,now).confidence;
}
Check(Confidence(1,11)=="Low"&&Confidence(2,0)=="Moderate"&&Confidence(12,0)=="Higher","coverage confidence");
HistoryView Week(string prefix,double cpu,double ram,int peakHour){
    var bins=Enumerable.Range(0,168).Select(i=>{
        long hour=now/3600000*3600000-i*3600000;
        long last=Math.Min(now,hour+3599000);
        int samples=(int)((last-hour)/1000)+1;
        return anchor with {time=hour,firstMs=hour,lastMs=last,pairedLastMs=last,
            cpu=i==peakHour?cpu:1,ram=i==peakHour?ram:1,samples=samples,pairedSamples=samples,
            cpuTemp=null,gpuTemp=null,gap=false};
    }).ToArray();
    return new(prefix,"week",3600000,bins,null);
}
var pz=Week("PZ",35,8,167);
var val=Week("VAL",25,4,12);
var shared=new Dictionary<string,char>{{"PZ",'D'},{"VAL",'D'}};
var machine=new HostReading(now,30,18,32){Volumes=new Dictionary<char,VolumeReading>{{'D',new(0,500)}}};
Check(ResourcePlanning.Project([],machine,now).confidence=="Insufficient","empty targets");
Check(ResourcePlanning.Project([pz with{points=new HistoryPoint?[168]}],machine,now)
    is {confidence:"Insufficient",cpu:null,ram:null},"empty week");
var both=ResourcePlanning.Project([pz,val],machine,now,shared);
Check(both is {hours:168,confidence:"Higher",warning:true,cpu:60,ram:12}&&
    both.detail.Contains("90% CPU")&&both.detail.Contains("2 GiB free")&&
    both.profiles.All(x=>x.freeGiB==0&&x.totalGiB==500&&x.diskMs==now),"shared host and full volume");
var quiet=machine with{cpu=29,ram=16};
Check(ResourcePlanning.Project([val,pz],quiet,now,shared)
    is {warning:true,headline:"A selected game drive is full"},"full drive masked by spare CPU and RAM");
Check(ResourcePlanning.Project([val,pz],quiet with{Volumes=new Dictionary<char,VolumeReading>{{'D',new(40,500)}}},now,shared)
    is {warning:false,cpu:60,ram:12},"below CPU and memory pressure thresholds");
// Isolate the strict memory limits from CPU and disk warnings.
bool MemoryWarning(double capacity,double used) =>
    ResourcePlanning.Project([val],quiet with{ramTotal=capacity,ram=used},now).warning;
Check(!MemoryWarning(32,24.8)&&MemoryWarning(32,24.800001),"10% free memory boundary");
Check(!MemoryWarning(8,3)&&MemoryWarning(8,3.000001),"1 GiB free memory boundary");
foreach(double invalid in new[]{double.NaN,double.NegativeInfinity,double.PositiveInfinity,double.MaxValue}){
    Check(ResourcePlanning.Project([val],quiet with{ram=invalid},now).host==null&&
        ResourcePlanning.Project([val],quiet with{ramTotal=invalid},now).host==null,
        "invalid host memory reached projection");
    Check(ResourcePlanning.Project([val with{
        points=val.points.Select(p=>p! with{ram=invalid}).ToArray()}],quiet,now).ram==null,
        "invalid profile memory reached projection");
}
Check(ResourcePlanning.Project(Enumerable.Range(0,32).Select(i=>Week($"P{i}",1,1e9,12)).ToList(),
    quiet with{ramTotal=1e9,ram=1e9},now) is {warning:true,ram:32e9},"maximum valid memory projection");
Console.WriteLine("PASS strict free memory boundaries at 10% and 1 GiB");
Check(ResourcePlanning.Project([pz,val],machine with{time=now-5001},now,shared)
    .profiles.All(x=>x.freeGiB==null&&x.diskMs==0),"stale shared capacity");
Check(ResourcePlanning.Project([pz with{warning="Incomplete checkpoint"},val],machine,now)
    .confidence=="Low","incomplete history promoted");
Console.WriteLine("PASS empty and 168-hour histories, independent peaks, shared disk, stale capacity and confidence");
now+=7L*86400000;
Check(Estimate(one).ram==null,"old demand expired");
Console.WriteLine("PASS H01 known launches, independent peaks, paired source time, group estimates, missing data and confidence");

string store=Path.Combine(plan,"Logs","Desktop","PerformanceHistory","rollups-v1.json");
var original=File.ReadAllBytes(store);
Directory.CreateDirectory(store+".tmp");
history=new PerformanceHistory(plan,()=>now);
Host(10,8,90);
Check(SpinWait.SpinUntil(()=>history.CurrentHost?.time==now,5000),"checkpoint owner startup");
var second=new PerformanceHistory(plan,()=>now);
second.Sample(JsonSerializer.SerializeToElement(new{cpu=9,ram=2,ramTotal=8}),null);
await second.Finish();
Check(second.Query("","hour").warning!=null&&second.CurrentHost?.cpu==9,"second writer isolation");
await history.Finish();
Check(history.Query("","hour").warning!=null&&File.ReadAllBytes(store).SequenceEqual(original),"checkpoint failure preserved prior file");
Directory.Delete(store+".tmp");
var corrupted=System.Text.Json.Nodes.JsonNode.Parse(original)!;
var malformed=corrupted["P1"]!["Rings"]![2]!.AsArray().First(x=>x!=null)!["Point"]!;
malformed["pairedLastMs"]=now+1;
File.WriteAllText(store,corrupted.ToJsonString());
history=new PerformanceHistory(plan,()=>now);
await history.Finish();
Check(history.Query("","hour").warning!=null,"impossible timestamp accepted");
using(var huge=new FileStream(store,FileMode.Create,FileAccess.Write))huge.SetLength(16*1024*1024+1);
history=new PerformanceHistory(plan,()=>now);
Host(20,8,90);
await history.Finish();
Check(history.Query("","hour").warning!=null&&new FileInfo(store).Length==16*1024*1024+1,"oversized input replaced");
Console.WriteLine("PASS H05 writer exclusion, blocked checkpoint, malformed paired time and oversized restore preservation");

now=start;
history=new PerformanceHistory(Directory.CreateDirectory(Path.Combine(args[0],"disk-quality")).FullName,()=>now);
void Disks(params object[] disks)=>history.Sample(JsonSerializer.SerializeToElement(new{disks}),"C:");
Host(1,1,90);
now+=1000;
Disks(new{drive="C:",free=201,total=200});
now+=1000;
Disks(new{drive="C:",free=80,total=200,read=500},new{drive="c:",free=70,total=200,read=800});
await history.Finish();
var ambiguous=history.Query("","hour").points[^1]!;
Check(ambiguous.diskGrowthGiB==null&&ambiguous.read==4,"ambiguous disk published growth or throughput");
Check(history.CurrentHost!.Volumes!['C']==new VolumeReading(null,null),"duplicate drive capacity");
Console.WriteLine("PASS invalid and duplicate volume observations excluded from growth and throughput");

history=new PerformanceHistory(Directory.CreateDirectory(Path.Combine(args[0],"cycles")).FullName,()=>now);
for(int cycle=0;cycle<5;cycle++){
    now=start+cycle*60000;
    long launch=now;
    for(int tick=0;tick<3;tick++){
        now=launch+tick*1000;
        Observe(new{prefix="PZ",profileRevision=rev,online=true,started=launch,pid=700,players=cycle,
            playersObserved=now,playersUntil=now+1000,tree=new{time=now,cpu=10,ram=3}});
    }
    now+=1000;
    Observe(new{prefix="PZ",profileRevision=rev,online=false,started=launch,pid=700,tree=new{time=now,cpu=99,ram=100}});
}
await history.Finish();
var cycles=history.Query("PZ","hour").points.TakeLast(5).ToArray();
for(int i=0;i<5;i++)Check(cycles[i] is {samples:3,pairedSamples:3,uptimeSec:2,crashes:0,ram:3,cpu:10} cyclePoint&&
    cyclePoint.players==i&&cyclePoint.markers.Contains("Launch observed"),"cycle identity, uptime or stopped sample");
Console.WriteLine("PASS five synthetic PZ cycles with reused PID, changing players and ignored stopped readings");

namespace Ecc.Desktop {
    internal static class DesktopTrace {
        public static void Log(string level,string area,string message,double ms=0){}
    }
}
