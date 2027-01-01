using System.Diagnostics;
using System.Text.Json;
using System.Threading.Channels;

namespace Ecc.Desktop;

internal sealed record VolumeReading(double? Free,double? Total);
internal sealed record HostReading(long time,double? cpu,double? ram,double? ramTotal)
{
    // Session-only. Publish the drive readings and their timestamp as one
    // snapshot. Only the requested numeric capacity may cross the UI boundary.
    [System.Text.Json.Serialization.JsonIgnore]
    internal IReadOnlyDictionary<char,VolumeReading>? Volumes { get; init; }
}
internal sealed record HistoryView(string prefix,string range,long stepMs,HistoryPoint?[] points,string? warning);
internal sealed record HistoryPoint(long time,int samples,double? cpu,double? ram,double? cpuTemp,double? gpuTemp,
    int? players,long? uptimeSec,int crashes,double? diskGrowthGiB,double? read,double? write,string[] markers,
    long lastMs,bool gap,int pairedSamples,long pairedLastMs,long firstMs);

// A single background owner drains verified native observations. Never ingest
// web-view telemetry, log lines or credentials. Checkpoints sit outside REC.
internal sealed class PerformanceHistory
{
    private static readonly (string Name,long Step,int Count)[] Windows=[
        ("hour",60_000,60),("day",900_000,96),("week",3_600_000,168),("month",21_600_000,120)];
    private const int Capacity=65,MaxBytes=16*1024*1024;
    private const string Area="Performance history";
    private sealed record Bucket(HistoryPoint Point,string Revision,double? FirstFree,double? Total);
    private sealed class Series
    {
        public Bucket?[][] Rings { get; init; }=Windows.Select(w=>new Bucket?[w.Count]).ToArray();
        public long Latest { get; set; }
        public long Started { get; set; }
        public string Revision { get; set; }="";
        public long LastTree { get; set; }
        public long? HostUptime { get; set; }
        public string? Drive { get; set; }
    }
    private sealed record Input(long Now,JsonElement Host,string? Drive,JsonElement Servers,string[] Crashes);
    private readonly Channel<Input> queue=Channel.CreateBounded<Input>(64);
    private readonly Dictionary<string,Series> lines=new() {[""]=new()};
    private readonly object gate=new();
    private readonly Func<long> now;
    private readonly Task owner;
    private volatile string? warning="Loading performance history.";
    private volatile HostReading? latest;
    private int dropped;
    internal HostReading? CurrentHost=>latest;

    internal PerformanceHistory(string root,Func<long>? clock=null)
    {
        now=clock??(()=>DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
        owner=Task.Run(()=>Run(root));
    }
    internal Task Finish(){queue.Writer.TryComplete();return owner;}
    private static JsonElement Get(JsonElement row,string field)=>
        row.ValueKind==JsonValueKind.Object&&row.TryGetProperty(field,out var value)?value:default;
    private static string Text(JsonElement row,string field)=>Get(row,field) is {ValueKind:JsonValueKind.String} v?v.GetString()!:"";
    private static long Stamp(JsonElement row,string field)=>
        Get(row,field) is {ValueKind:JsonValueKind.Number} v&&v.TryGetInt64(out var n)&&n>0?n:0;
    private static double? Value(JsonElement row,string field,double max=1e9)=>
        Get(row,field) is {ValueKind:JsonValueKind.Number} v&&v.TryGetDouble(out var n)&&n>=0&&n<=max?n:null;
    private static bool Prefix(string s)=>s.Length is >0 and <=32&&s.All(c=>char.IsAsciiLetterOrDigit(c)||c is '_' or '-');
    private static bool Revision(string s)=>s.Length==64&&s.All(char.IsAsciiHexDigit);
    internal static char? DriveLetter(string? drive)=>
        drive is {Length:2}&&char.IsAsciiLetter(drive[0])&&drive[1]==':'?char.ToUpperInvariant(drive[0]):null;
    private static IReadOnlyDictionary<char,VolumeReading>? Volumes(JsonElement disks)
    {
        if(disks.ValueKind!=JsonValueKind.Array||disks.GetArrayLength() is <1 or >26)return null;
        var values=new Dictionary<char,VolumeReading>(disks.GetArrayLength());
        foreach(var disk in disks.EnumerateArray()){
            if(DriveLetter(Text(disk,"drive")) is not char key)continue;
            var total=Value(disk,"total");
            var free=Value(disk,"free");
            if(total==0)total=null;
            if(free>total)free=null;
            if(!values.TryAdd(key,new(free,total)))values[key]=new(null,null);
        }
        return values;
    }
    private void Submit(Input item)
    {
        if(!queue.Writer.TryWrite(item)&&Interlocked.Increment(ref dropped)==1)
            DesktopTrace.Log("ERROR",Area,"History queue unavailable. Some observations were missed.");
    }
    internal void Sample(JsonElement host,string? drive)
    {
        if(host.ValueKind==JsonValueKind.Object)Submit(new(now(),host.Clone(),drive,default,[]));
    }
    internal void Observe(JsonElement result)
    {
        if(Get(result,"servers") is not {ValueKind:JsonValueKind.Array} rows)return;
        // This notice is emitted only by CrashPolicy after a verified unexpected
        // exit. A missing row, intentional shutdown or failed retry is not a crash.
        var notices=Get(result,"notices");
        string[] crashes=notices.ValueKind!=JsonValueKind.Array?[]:notices.EnumerateArray()
            .Where(n=>Text(n,"level")=="WARN"&&Text(n,"text").StartsWith("An owned server exited unexpectedly. Automatic restart in ",StringComparison.Ordinal))
            .Select(n=>Text(n,"prefix")).Where(Prefix).Distinct().Take(64).ToArray();
        if(rows.GetArrayLength()!=0||crashes.Length!=0)Submit(new(now(),default,null,rows.Clone(),crashes));
    }

    internal HistoryView Query(string prefix,string range,string? revision=null)
    {
        var w=Windows.First(x=>x.Name==range);
        var at=now();
        long first=(at/w.Step-w.Count+1)*w.Step;
        var result=new HistoryPoint?[w.Count];
        lock(gate){
            string? message=warning;
            if(dropped!=0)message="Some observations were missed. "+message;
            if(lines.TryGetValue(prefix.ToUpperInvariant(),out var line)){
                if(line.Latest>at)message??="Clock moved back. Future observations were excluded.";
                var ring=line.Rings[Array.IndexOf(Windows,w)];
                for(int i=0;i<result.Length;i++){
                    long start=first+i*w.Step;
                    if(start<0)continue;
                    var b=ring[start/w.Step%w.Count];
                    if(b==null||b.Point.time!=start||b.Point.lastMs>at)continue;
                    if(revision!=null&&(!Revision(revision)||b.Revision!=revision)){
                        message??="Older or mixed profile revisions were excluded.";
                        continue;
                    }
                    var p=b.Point;
                    bool gap=p.gap||p.firstMs-start>10000||Math.Min(start+w.Step,at)-p.lastMs>10000;
                    result[i]=p with {gap=gap,markers=p.markers.ToArray()};
                }
            }
            return new(prefix,range,w.Step,result,message);
        }
    }

    private Series? Find(string key,long at)
    {
        if(lines.TryGetValue(key,out var existing))return existing;
        if(lines.Count==Capacity){
            var stale=lines.FirstOrDefault(x=>x.Key!=""&&at-x.Value.Latest>=30L*86400000);
            if(stale.Key==null){Interlocked.Increment(ref dropped);return null;}
            lines.Remove(stale.Key);
        }
        return lines[key]=new();
    }
    private static double? Peak(double? a,double? b)=>a==null?b:b==null?a:Math.Max(a.Value,b.Value);
    private static void Add(Series line,long at,double? cpu=null,double? ram=null,double? cpuTemp=null,
        double? gpuTemp=null,double? free=null,double? total=null,double? read=null,double? write=null,
        long? uptime=null,int? players=null,int crashes=0,string? marker=null,long? measuredAt=null)
    {
        if(at<line.Latest)return;
        bool interrupted=line.Latest>0&&at-line.Latest>10000;
        bool paired=cpu!=null&&ram!=null;
        line.Latest=at;
        for(int i=0;i<Windows.Length;i++){
            var w=Windows[i];
            long start=at/w.Step*w.Step,index=at/w.Step%w.Count;
            var prior=line.Rings[i][index];
            if(prior?.Point.time!=start)prior=null;
            var p=prior?.Point;
            bool gap=p?.gap==true||interrupted;
            var marks=p?.markers??[];
            if(marker!=null&&!marks.Contains(marker))marks=[..marks,marker];
            if(interrupted&&!marks.Contains("Sampling resumed"))marks=[..marks,"Sampling resumed"];
            bool same=prior==null||prior.Revision==line.Revision;
            bool diskOk=prior!=null&&prior.Total==total&&!gap;
            var point=new HistoryPoint(start,(p?.samples??0)+(crashes==0?1:0),Peak(p?.cpu,cpu),Peak(p?.ram,ram),
                Peak(p?.cpuTemp,cpuTemp),Peak(p?.gpuTemp,gpuTemp),
                players==null?p?.players:Math.Max(players.Value,p?.players??0),
                uptime==null?p?.uptimeSec:Math.Max(uptime.Value,p?.uptimeSec??0),
                (p?.crashes??0)+crashes,diskOk?prior!.FirstFree-free:null,Peak(p?.read,read),Peak(p?.write,write),
                marks,at,gap,(p?.pairedSamples??0)+(paired?1:0),paired?measuredAt??at:p?.pairedLastMs??0,p?.firstMs??at);
            line.Rings[i][index]=new(point,same?line.Revision:"mixed",
                prior==null?free:diskOk?prior.FirstFree:null,total);
        }
    }

    private void Ingest(Input item)
    {
        long at=item.Now;
        var host=item.Host;
        if(host.ValueKind==JsonValueKind.Object){
            var line=lines[""];
            if(at<=line.Latest)return;
            var disks=Get(host,"disks");
            var volumes=Volumes(disks);
            VolumeReading? capacity=null;
            JsonElement disk=default;
            if(volumes!=null&&DriveLetter(item.Drive) is char letter){
                capacity=volumes.GetValueOrDefault(letter);
                foreach(var candidate in disks.EnumerateArray()){
                    if(DriveLetter(Text(candidate,"drive"))!=letter)continue;
                    if(disk.ValueKind!=JsonValueKind.Undefined){disk=default;break;}
                    disk=candidate;
                }
            }
            var cpu=Value(host,"cpu",100);
            var ram=Value(host,"ram");
            var total=Value(host,"ramTotal");
            if(ram>total)ram=null;
            latest=new(at,cpu,ram,total){Volumes=volumes};
            var uptime=Environment.TickCount64/1000;
            var moved=line.Drive!=null&&line.Drive!=item.Drive;
            string? change=moved?"ECC drive changed":uptime<line.HostUptime?"Host restarted":null;
            line.Drive=item.Drive is {Length:2} drive&&char.IsAsciiLetter(drive[0])&&drive[1]==':'?drive:null;
            line.HostUptime=uptime;
            Add(line,at,cpu,ram,Value(host,"cpuTemp",200),Value(host,"gpuTemp",200),
                moved||capacity?.Total==null?null:capacity.Free,capacity?.Total,Value(disk,"read"),Value(disk,"write"),uptime,marker:change);
            return;
        }
        foreach(var key in item.Crashes){
            var line=Find(key.ToUpperInvariant(),at);
            if(line!=null)Add(line,at,crashes:1,marker:"Unexpected exit");
        }
        foreach(var row in item.Servers.EnumerateArray()){
            var prefix=Text(row,"prefix").ToUpperInvariant();
            var rev=Text(row,"profileRevision");
            long started=Stamp(row,"started");
            if(!Prefix(prefix)||!Revision(rev)||Get(row,"online").ValueKind!=JsonValueKind.True||
                Get(row,"unknown").ValueKind==JsonValueKind.True||started==0||started>at||Stamp(row,"pid")==0)continue;
            var line=Find(prefix,at);
            if(line==null||at<=line.Latest||started<line.Started)continue;
            string? marker=line.Revision!=""&&line.Revision!=rev?"Profile changed":line.Started!=started?"Launch observed":null;
            line.Started=started;
            line.Revision=rev;
            long observed=Stamp(row,"playersObserved");
            int? players=observed>=started&&observed<=at&&Stamp(row,"playersUntil")>at&&
                Get(row,"players") is {ValueKind:JsonValueKind.Number} count&&count.TryGetInt32(out int n)&&n>=0?n:null;
            var tree=Get(row,"tree");
            long stamp=Stamp(tree,"time");
            if(stamp<started||stamp<=line.LastTree||at-stamp is <0 or >5000)tree=default;
            else line.LastTree=stamp;
            // PerformanceBridge emits each field only for Valid readings. Its
            // quality field describes disk reads alone, independent of CPU/RAM.
            Add(line,at,Value(tree,"cpu",100),Value(tree,"ram"),read:Value(tree,"read"),write:Value(tree,"write"),
                uptime:(at-started)/1000,players:players,marker:marker,measuredAt:stamp);
        }
    }

    private static void Guard(string path)
    {
        // Recheck the parent chain at checkpoint time as well as at startup.
        for(string? part=Path.GetFullPath(path);part!=null;part=Path.GetDirectoryName(part)){
            try{
                if((File.GetAttributes(part)&FileAttributes.ReparsePoint)!=0)throw new IOException("Linked storage.");
            }catch(FileNotFoundException){}catch(DirectoryNotFoundException){}
        }
    }

    private void Load(string file)
    {
        Guard(file);
        if(!File.Exists(file))return;
        using var stream=File.OpenRead(file);
        if(stream.Length>MaxBytes)throw new InvalidDataException();
        var saved=JsonSerializer.Deserialize<Dictionary<string,Series>>(stream)??throw new InvalidDataException();
        if(saved.Count>Capacity||!saved.ContainsKey(""))throw new InvalidDataException();
        foreach(var (key,line) in saved){
            if((key!=""&&(!Prefix(key)||key!=key.ToUpperInvariant()))||line.Rings.Length!=Windows.Length||
               line.Latest<0||line.LastTree<0||line.LastTree>line.Latest||line.Started<0||line.Started>line.Latest||
               (line.Drive!=null&&(line.Drive.Length!=2||!char.IsAsciiLetter(line.Drive[0])||line.Drive[1]!=':'))||
               (line.Revision!=""&&!Revision(line.Revision)))throw new InvalidDataException();
            for(int i=0;i<Windows.Length;i++){
                var w=Windows[i];
                if(line.Rings[i].Length!=w.Count)throw new InvalidDataException();
                for(int j=0;j<w.Count;j++){
                    if(line.Rings[i][j] is not {} b)continue;
                    var p=b.Point;
                    if(p.time<=0||p.time%w.Step!=0||p.time/w.Step%w.Count!=j||p.firstMs<p.time||
                        p.lastMs<p.firstMs||p.lastMs>=p.time+w.Step||p.lastMs>line.Latest||
                        p.samples<0||p.pairedSamples<0||p.pairedSamples>p.samples||p.crashes<0||
                        (p.pairedSamples==0?p.pairedLastMs!=0:
                            p.cpu==null||p.ram==null||p.pairedLastMs<p.firstMs-5000||p.pairedLastMs>p.lastMs)||
                        p.cpu is <0 or >100||p.ram is <0 or >1e9||p.players<0||p.uptimeSec<0||
                        p.cpuTemp is <0 or >200||p.gpuTemp is <0 or >200||p.write is <0 or >1e9||p.read is <0 or >1e9||
                        b.FirstFree is <0 or >1e9||b.Total is <0 or >1e9||p.diskGrowthGiB is <-1e9 or >1e9||
                        (b.Revision is not ("" or "mixed")&&!Revision(b.Revision))||
                        p.markers.Length>6||p.markers.Any(x=>x is not ("Sampling resumed" or "Profile changed" or "Launch observed" or "Unexpected exit" or "ECC drive changed" or "Host restarted")))
                        throw new InvalidDataException();
                }
            }
        }
        lock(gate){
            foreach(var (key,line) in saved)lines[key]=line;
        }
    }

    // Inactive profiles must also age out on disk. Never fill a hole with the
    // last visible value or retain expired observations in unused ring slots.
    private void Prune(long at)
    {
        lock(gate){
            foreach(var (key,line) in lines){
                if(key!=""&&at-line.Latest>=30L*86400000){lines.Remove(key);continue;}
                for(int i=0;i<Windows.Length;i++){
                    var w=Windows[i];
                    long first=(at/w.Step-w.Count+1)*w.Step;
                    var ring=line.Rings[i];
                    for(int j=0;j<ring.Length;j++)
                        if(ring[j]?.Point.time<first)ring[j]=null;
                }
            }
        }
    }

    // Synchronous JSON checkpoint writes run on the history owner. Enforce the
    // quota as bytes arrive so even an interrupted temporary file stays bounded.
    private sealed class Checkpoint(string path):FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None)
    {
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            if(Position+buffer.Length>MaxBytes)throw new InvalidDataException();
            base.Write(buffer);
        }
        public override void Write(byte[] buffer,int offset,int count)
        {
            if(Position+count>MaxBytes)throw new InvalidDataException();
            base.Write(buffer,offset,count);
        }
    }

    private void Save(string dataRoot,string file)
    {
        var timer=Stopwatch.StartNew();
        try{
            Prune(now());
            string temp=file+".tmp";
            StorageInventory.CheckOwnership(dataRoot);
            Guard(file);
            Guard(temp);
            if(File.Exists(temp))File.Delete(temp);
            using(var stream=new Checkpoint(temp)){
                JsonSerializer.Serialize(stream,lines);
                stream.Flush(true);
            }
            StorageInventory.CheckOwnership(dataRoot);
            Guard(file);
            File.Move(temp,file,true);
            if(warning!=null)DesktopTrace.Log("CONTEXT",Area,"History storage recovered.");
            warning=null;
        }catch(Exception ex){
            if(warning==null)DesktopTrace.Log("ERROR",Area,"Checkpoint failed ("+ex.GetType().Name+"). Retrying in five minutes.");
            warning="History checkpoint failed. Recent data is held in memory.";
        }finally{DesktopTrace.Log("PERF",Area,"History checkpoint",timer.Elapsed.TotalMilliseconds);}
    }

    private async Task Run(string root)
    {
        var dataRoot=root;
        FileStream? lease=null;
        string? path=null;
        try{
            StorageInventory.CheckOwnership(dataRoot);
            Guard(root);
            foreach(var name in new[]{"Logs","Desktop","PerformanceHistory"}){
                root=Path.Combine(root,name);
                Guard(root);
                Directory.CreateDirectory(root);
            }
            string ownerFile=Path.Combine(root,".owner");
            Guard(ownerFile);
            lease=new FileStream(ownerFile,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
            string file=Path.Combine(root,"rollups-v1.json");
            Load(file);
            path=file;
            warning=null;
            DesktopTrace.Log("CONTEXT",Area,"Tracking host and up to 64 profiles for 30 days. Missing observations stay unknown.");
        }catch(Exception ex){
            warning="History storage unavailable. Showing this session only.";
            DesktopTrace.Log("ERROR",Area,warning+" ("+ex.GetType().Name+")");
        }
        using(lease){
            bool dirty=false;
            long next=Environment.TickCount64+300000;
            await foreach(var item in queue.Reader.ReadAllAsync()){
                lock(gate)Ingest(item);
                dirty=true;
                if(path!=null&&Environment.TickCount64>=next){
                    Save(dataRoot,path);
                    next=Environment.TickCount64+300000;
                    dirty=warning!=null;
                }
            }
            if(path!=null&&dirty)Save(dataRoot,path);
            DesktopTrace.Log("DEBUG",Area,"History worker stopped.");
        }
    }
}
