using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Threading.Channels;

namespace Ecc.Desktop;

// The hardware sampler never touches storage or waits for the recorder. As in
// Classic, the multi-day preset changes the next session, not the current one.
internal sealed class DesktopRecording
{
    private const long SegmentBytes=32L*1024*1024;
    private const long Reserve=256L*1024*1024;
    private static readonly System.Text.RegularExpressions.Regex Segment=new(@"^Performance-[0-9]{8}-[0-9]{9}-[a-f0-9]{32}\.jsonl\z");
    private readonly Func<string,long> available;
    private readonly Action<FileStream> flush;
    private long archived;
    [System.Runtime.InteropServices.DllImport("kernel32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern bool GetDiskFreeSpaceEx(string directory,out long free,IntPtr capacity,IntPtr totalFree);
    private static long Free(string path)=>GetDiskFreeSpaceEx(path+Path.DirectorySeparatorChar,out var free,IntPtr.Zero,IntPtr.Zero)
        ?free:throw new IOException("Cannot determine recording space.");
    private static long NextBudget=>(DesktopPreferences.MultiDayBudget?4L:1L)<<30;
    private sealed record SampleRow(byte[] Data,int Events,bool Debug,DateTime Utc);
    private readonly Channel<SampleRow> samples=Channel.CreateBounded<SampleRow>(32);
    private const string Folder="Logs/Desktop/Recordings/";
    private sealed record Session(Guid sessionId,DateTime startedUtc,DateTime? endedUtc,DateTime? lastWriteUtc,
        long written,long eventCount,long bytesWritten,string destination,string outcome,bool debug)
    {
        public long diagnosticEvents=>eventCount;
        public long elapsedSeconds=>(long)Math.Max(0,((endedUtc??DateTime.UtcNow)-startedUtc).TotalSeconds);
        public string[] categories=>debug?["DEBUG","ERROR","WARN","CONTEXT","PERF","Host","Drives"]:["ERROR","WARN","CONTEXT","PERF","Host","Drives"];
    }
    private sealed record Ledger(Session? active,Session[] history);
    private volatile Session? current;
    private volatile Session[] history=[];
    private string LedgerPath=>Path.Combine(directory,".ecc-recording.json");
    private long pendingSince;
    private static Session Complete(Session item,string outcome,DateTime end)=>
        item with {outcome=outcome,endedUtc=end};
    private void Save(Session? active,Session[] prior)
    {
        StorageInventory.CheckOwnership(root);
        DiagnosticExports.Check(LedgerPath);
        var temp=LedgerPath+"."+Guid.NewGuid().ToString("N")+".tmp";
        using(var file=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
            JsonSerializer.Serialize(file,new Ledger(active,prior));
            file.Flush(true);
        }
        StorageInventory.CheckOwnership(root);
        DiagnosticExports.Check(LedgerPath);
        File.Move(temp,LedgerPath,true);
    }
    // The active checkpoint stores totals BEFORE its segment. Replaying only that
    // segment also covers a crash during the move into RecordingArchive.
    private void Recover()
    {
        if(!File.Exists(LedgerPath))return;
        Guard(LedgerPath);
        if(new FileInfo(LedgerPath).Length>262144)throw new InvalidDataException();
        var ledger=JsonSerializer.Deserialize<Ledger>(File.ReadAllBytes(LedgerPath))??throw new InvalidDataException();
        static bool Valid(Session entry)=>entry!=null&&entry.destination!=null&&
            (entry.destination==Folder||(entry.destination.StartsWith(Folder,StringComparison.Ordinal)&&
            Segment.IsMatch(entry.destination[Folder.Length..])))&&entry.outcome is "Stopped" or "Failed" or "Interrupted" or "Recording";
        if(ledger.history==null||!ledger.history.All(Valid))throw new InvalidDataException();
        history=ledger.history;
        if(ledger.active is not {} active)return;
        if(!Valid(active))throw new InvalidDataException();
        if(active.destination!=Folder){
            string name=active.destination[Folder.Length..];
            string path=Path.Combine(directory,name);
            if(!File.Exists(path)){
                var archive=Path.Combine(root,"Logs","Desktop","RecordingArchive");
                if(Directory.Exists(archive))Guard(archive);
                path=Path.Combine(archive,name);
            }
            // The checkpoint excludes this segment. A missing file cannot be
            // treated as zero samples or replaced by a plausible-looking total.
            Guard(path);
            using var file=File.OpenRead(path);
            DiagnosticExports.Verify(file.SafeFileHandle,path);
            if(file.Length>SegmentBytes)throw new InvalidDataException();
            var data=new byte[(int)file.Length];
            file.ReadExactly(data);
            int start=0;
            for(int i=0;i<data.Length;i++){
                if(data[i]!=10)continue;
                using var doc=JsonDocument.Parse(data.AsMemory(start,i-start));
                var row=doc.RootElement;
                // A later partial append can change the file modification time.
                // Only a complete, timestamped JSONL row establishes coverage.
                if(!row.TryGetProperty("utc",out var stamp)||stamp.ValueKind!=JsonValueKind.String||
                    !stamp.TryGetDateTime(out var utc)||utc.Kind!=DateTimeKind.Utc)throw new InvalidDataException();
                int events=row.TryGetProperty("journal.events",out var array)?array.GetArrayLength():0;
                active=active with {written=active.written+1,eventCount=active.eventCount+events,
                    startedUtc=active.written==0?utc:active.startedUtc,
                    bytesWritten=active.bytesWritten+i-start+1,lastWriteUtc=utc};
                start=i+1;
            }
        }
        var recovered=Complete(active,"Interrupted",active.lastWriteUtc??active.startedUtc);
        var prior=Prepend(recovered);
        Save(null,prior);
        history=prior;
    }
    private Session[] Prepend(Session entry)=>history.Where(s=>s.sessionId!=entry.sessionId).Prepend(entry).Take(64).ToArray();
    private readonly Channel<bool> wake=Channel.CreateBounded<bool>(1);
    private readonly Task writer;
    private readonly string root,directory;
    private long next,retained,budget,dropped,retries;
    private volatile bool closing;
    // A stop is a recording boundary even before the first hardware sample.
    // Capture only bounded metadata here. Encoding and disk work stay on the writer.
    private sealed record StopBatch(object[] Events,bool Debug,DateTime Utc);
    private readonly Channel<StopBatch> stops=Channel.CreateBounded<StopBatch>(32);
    private bool Stopping=>stops.Reader.Count!=0;
    private readonly object admission=new();
    private long usableBytes=-1;
    private int retry;
    private sealed record Health(string State,string Message);
    private volatile Health health=new("Off","Recording is off.");
    private int failedStops;
    internal int FailedStops=>Volatile.Read(ref failedStops);
    internal bool Idle=>!DesktopPreferences.Recording && !Stopping && samples.Reader.Count==0 && current==null && health.State=="Off" && !writer.IsCompleted;

    internal DesktopRecording(string root,Func<string,long>? available=null,Action<FileStream>? flush=null)
    {
        this.available=available??Free;
        this.flush=flush??(output=>output.Flush(true));
        this.root=Path.GetFullPath(root);
        directory=Path.Combine(this.root,"Logs","Desktop","Recordings");
        DesktopTrace.OpenRecordingCapture();
        writer=Task.Run(Write);
    }
    internal sealed record Summary(string state,string outcome,bool enabled,DateTime? lastWriteUtc,
        string[] categories,long retainedBytes,long budgetBytes,long nextBudgetBytes,long written,long dropped);
    internal Summary OwnerStatus()=>(Summary)Status(false,true);
    internal object Status(bool includeHistory=true,bool summaryOnly=false)
    {
        var h=health;
        bool enabled=!closing&&DesktopPreferences.Recording;
        if(enabled&&h.State=="Off")h=new("Pending","Waiting for the first host sample.");
        if(Stopping||!enabled&&h.State!="Off")h=new("Stopping","Closing the current recording.");
        var prior=history;
        var item=current??(!enabled?prior.FirstOrDefault():null);
        var since=Interlocked.Read(ref pendingSince);
        string outcome=h.State switch{
            "Failed"=>"Failed","Blocked" or "Stopping"=>"Delayed",
            "Off"=>item?.outcome??"Idle",
            _ when since!=0&&Environment.TickCount64-since>5000=>"Delayed",
            "Active" when item?.lastWriteUtc is DateTime stamp&&DateTime.UtcNow-stamp<TimeSpan.FromSeconds(5)=>"Recording",
            _=>"Idle"
        };
        long budgetBytes=h.State is "Off" or "Pending"?NextBudget:Interlocked.Read(ref budget);
        // The browser summary never includes paths, writer messages, session IDs or history.
        if(summaryOnly)return new Summary(h.State,outcome,enabled,item?.lastWriteUtc,
            item?.categories??[],Interlocked.Read(ref retained),budgetBytes,NextBudget,item?.written??0,Interlocked.Read(ref dropped));
        long availableBytes=Interlocked.Read(ref usableBytes);
        return new {sessionId=item?.sessionId,startedUtc=item?.startedUtc,endedUtc=item?.endedUtc,
            usableBytes=availableBytes<0?(long?)null:availableBytes,
            elapsedSeconds=item?.elapsedSeconds??0,categories=item?.categories??[],eventCount=item?.eventCount??0,
            diagnosticEvents=item?.eventCount??0,bytesWritten=item?.bytesWritten??0,destination=item?.destination??Folder,
            lastWriteUtc=item?.lastWriteUtc,outcome,history=includeHistory?prior:null,enabled,state=h.State,message=h.Message,retainedBytes=Interlocked.Read(ref retained),
            budgetBytes,
            nextBudgetBytes=NextBudget,queued=samples.Reader.Count,written=item?.written??0,
            archivedFiles=Interlocked.Read(ref archived),dropped=Interlocked.Read(ref dropped),retries=Interlocked.Read(ref retries)};
    }
    internal void Retry()
    {
        if(!DesktopPreferences.Recording)RequestStop();
        Interlocked.Exchange(ref retry,1);
        wake.Writer.TryWrite(true);
    }
    private void RequestStop()
    {
        lock(admission){
            if(closing)return;
            var events=DesktopTrace.TakeRecordingEvents();
            if(events.Length==0&&Stopping)return;
            if(!stops.Writer.TryWrite(new(events,DesktopTrace.DebugEnabled,DateTime.UtcNow))){
                Interlocked.Increment(ref failedStops);
                Interlocked.Increment(ref dropped);
                DesktopTrace.MonitorError("Desktop recording","Recording stop queue full. The last event batch was lost. Wait for storage to recover before toggling REC again.");
            }
        }
    }
    internal void Sample(object host,string? eccDrive=null)
    {
        if(closing)return;
        if(!DesktopPreferences.Recording){
            next=0;
            if(current!=null||health.State!="Off"){
                RequestStop();
                wake.Writer.TryWrite(true);
            }
            return;
        }
        if(Stopping)return;
        long now=Environment.TickCount64;
        if(now<next)return;
        long elapsed=next==0?0:now-next+1950;
        next=now+1950;
        if(samples.Reader.Count==32){
            wake.Writer.TryWrite(true);
            long count=Interlocked.Increment(ref dropped);
            if(count==1||count%30==0)DesktopTrace.Log("WARN","Desktop recording",$"Queue full. {count} samples lost this session.");
            return;
        }
        var values=JsonSerializer.SerializeToElement(host);
        var row=new Dictionary<string,object>{{"utc",DateTime.UtcNow}};
        foreach(var item in values.EnumerateObject())
            if(item.Value.ValueKind==JsonValueKind.Number&&item.Name is "cpu" or "cpuTemp" or "hardwareAgeMs" or
                "ramAvailable" or "ram" or "ramTotal" or "gpu" or "gpuTemp" or "vram" or "vramTotal" or "networkIn" or "networkOut")
                row[item.Name]=item.Value;
        row["intervalMs"]=elapsed;
        row["queueDrops"]=Interlocked.Read(ref dropped);
        row["storageRetries"]=Interlocked.Read(ref retries);
        DesktopTrace.RecordingContext(row);
        if(values.TryGetProperty("disks",out var disks)&&disks.ValueKind==JsonValueKind.Array){
            int count=0;
            foreach(var disk in disks.EnumerateArray()){
                if(disk.ValueKind!=JsonValueKind.Object||!disk.TryGetProperty("drive",out var id)||
                   id.ValueKind!=JsonValueKind.String||id.GetString() is not {Length:2} drive||
                   !char.IsAsciiLetter(drive[0])||drive[1]!=':')continue;
                string prefix="disk."+char.ToUpperInvariant(drive[0])+".";
                row[prefix+"ecc"]=drive.Equals(eccDrive,StringComparison.OrdinalIgnoreCase)?1:0;
                int missing=0;
                foreach(string field in new[]{"free","total","busy","read","write"}){
                    if(disk.TryGetProperty(field,out var value)&&value.ValueKind==JsonValueKind.Number)
                        row[prefix+field]=value;
                    else missing++;
                }
                row[prefix+"missing"]=missing;
                count++;
            }
            row["disk.count"]=count;
        }
        Interlocked.CompareExchange(ref pendingSince,Environment.TickCount64,0);
        if(!samples.Writer.TryWrite(Encode(row)))Interlocked.Increment(ref dropped);
        wake.Writer.TryWrite(true);
    }
    private static SampleRow Encode(Dictionary<string,object> row,bool? debug=null)=>new(
        Encoding.UTF8.GetBytes(JsonSerializer.Serialize(row)+Environment.NewLine),
        row.GetValueOrDefault("journal.events") is Array events?events.Length:0,debug??DesktopTrace.DebugEnabled,
        (DateTime)row["utc"]);
    internal Task Finish()
    {
        lock(admission)closing=true;
        samples.Writer.TryComplete();
        wake.Writer.TryWrite(true);
        return writer;
    }
    private static void Guard(string path)
    {
        if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)
            throw new IOException("Linked storage is unavailable.");
    }
    private long Measure(bool create)
    {
        StorageInventory.CheckOwnership(root);
        DiagnosticExports.Check(directory);
        Guard(root);
        var cursor=root;
        foreach(var child in new[]{"Logs","Desktop","Recordings"}){
            cursor=Path.Combine(cursor,child);
            if(create)Directory.CreateDirectory(cursor);
            else if(!Directory.Exists(cursor))return 0;
            Guard(cursor);
        }
        if(create)return 0; // Enumerate only after acquiring the writer lock.
        long total=0;
        foreach(var file in new DirectoryInfo(directory).EnumerateFiles("Performance-*.jsonl")){
            if(!Segment.IsMatch(file.Name))continue;
            Guard(file.FullName);
            total=checked(total+file.Length);
        }
        return total;
    }
    // Called under the history lease. Same-volume moves never overwrite an
    // earlier archive. After interruption both folders remain reviewable.
    private void Archive()
    {
        StorageInventory.CheckOwnership(root);
        string archive=Path.Combine(root,"Logs","Desktop","RecordingArchive");
        DiagnosticExports.Check(archive);
        Directory.CreateDirectory(archive);
        Guard(archive);
        int moved=0;
        foreach(var file in new DirectoryInfo(directory).EnumerateFiles("Performance-*.jsonl")){
            if(!Segment.IsMatch(file.Name))continue;
            Guard(file.FullName);
            StorageInventory.CheckOwnership(root);
            File.Move(file.FullName,Path.Combine(archive,file.Name));
            Interlocked.Increment(ref archived);
            moved++;
        }
        retained=Measure(false);
        DesktopTrace.Log("CONTEXT","Desktop recording",$"Preserved {moved} segments in RecordingArchive outside the active budget.");
    }
    private sealed class Blocked(string message):IOException(message);
    private FileStream Acquire()
    {
        StorageInventory.CheckOwnership(root);
        var path=Path.Combine(directory,".ecc-recording.lock");
        DiagnosticExports.Check(path);
        if(File.Exists(path))Guard(path);
        try{return new FileStream(path,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);}
        catch(IOException ex) when((ex.HResult&0xffff)==32){
            throw new Blocked("Another recording or archive owns the folder. Retry after it closes.");
        }
    }
    private void Report(string state,string message,string level="CONTEXT")
    {
        if(health.State==state && health.Message==message)return;
        health=new(state,message);
        DesktopTrace.Log(level,"Desktop recording",message);
    }
    private static string Failure(Exception ex,bool flushing)=>ex switch {
        Blocked=>ex.Message,
        UnauthorizedAccessException=>"Access denied. Check write permissions for desktop recordings.",
        IOException when (ex.HResult&0xffff) is 39 or 112=>"Disk full. Free space on the recording drive.",
        _ when flushing=>"Flush failed. Check the recording drive before retrying.",
        _=>"Storage unavailable ("+ex.GetType().Name+"). Check access and free space."
    };
    private async Task Write()
    {
        FileStream? owner=null;
        string? path=null;
        long size=0,retryAfter=0;
        bool initialized=false;
        void Release(){
            path=null;
            owner?.Dispose();
            owner=null;
            initialized=false;
        }
        void Refresh(){
            retained=Measure(false);
            if(File.Exists(LedgerPath)){
                using var lease=Acquire();
                Recover();
            }
        }
        try{
            try{Refresh();}
            catch(Exception ex){Report("Off","Recording history unavailable ("+ex.GetType().Name+").","WARN");}
            while(await wake.Reader.WaitToReadAsync()){
                wake.Reader.TryRead(out _);
                bool finishing=closing;
                stops.Reader.TryPeek(out var cut);
                bool final=finishing&&cut==null;
                bool stop=final||cut!=null;
                bool manual=Interlocked.Exchange(ref retry,0)!=0;
                if(!stop&&!manual&&Environment.TickCount64<retryAfter)continue;
                if(final)cut=new(DesktopTrace.TakeRecordingEvents(final:true),DesktopTrace.DebugEnabled,DateTime.UtcNow);
                if(current==null&&!samples.Reader.TryPeek(out _) && !(cut?.Events.Length>0)){
                    if(final)break;
                    if(manual){
                        try{Refresh();Report("Off","Recording is off.");}
                        catch(Exception ex){Report("Off","Recording history unavailable ("+ex.GetType().Name+").","WARN");}
                    }
                    if(cut!=null){
                        stops.Reader.TryRead(out _);
                        if(closing||Stopping)wake.Writer.TryWrite(true);
                    }
                    continue;
                }
                if(current==null){
                    budget=NextBudget;
                    // The writer may be delayed until shutdown. Keep the time and
                    // mode of the first admitted sample, even with a stop queued.
                    samples.Reader.TryPeek(out var first);
                    current=new(Guid.NewGuid(),first?.Utc??cut?.Utc??DateTime.UtcNow,null,null,0,0,0,Folder,"Recording",
                        first?.Debug??cut?.Debug??DesktopTrace.DebugEnabled);
                }
                bool flushing=false;
                SampleRow? tail=null;
                if(cut is {Events.Length:>0})
                    tail=Encode(new(){{"utc",cut.Utc},{"journal.events",cut.Events}},cut.Debug);
                try{
                    if(retryAfter!=0)Interlocked.Increment(ref retries);
                    if(owner==null){
                        DesktopTrace.Log("DEBUG","Desktop recording","Checking recording storage and exclusive writer access before saving samples.");
                        Measure(true);
                        owner=Acquire();
                    }
                    if(!initialized){
                        Recover();
                        Save(current,history);
                        initialized=true;
                    }
                    if(path==null||retryAfter!=0)retained=Measure(false);
                    while(samples.Reader.TryPeek(out var queued)||tail!=null){
                        var sample=queued??tail!;
                        var data=sample.Data;
                        Interlocked.Exchange(ref usableBytes,-1);
                        long free=Math.Max(0,available(directory)-Reserve);
                        StorageInventory.CheckOwnership(root);
                        DiagnosticExports.Check(directory);
                        Interlocked.Exchange(ref usableBytes,free);
                        if(free<data.Length)
                            throw new Blocked("Low space. Keep 256 MiB free beyond the next sample. Retrying with buffered samples.");
                        if(retained+data.Length>budget){
                            path=null;
                            Archive();
                            if(retained+data.Length>budget)throw new Blocked("Review Recordings and RecordingArchive before retrying.");
                        }
                        if(path==null||size+data.Length>SegmentBytes||current.debug!=sample.Debug){
                            string name=$"Performance-{DateTime.UtcNow:yyyyMMdd-HHmmssfff}-{Guid.NewGuid():N}.jsonl";
                            string target=Path.Combine(directory,name);
                            DiagnosticExports.Check(target);
                            using(new FileStream(target,FileMode.CreateNew,FileAccess.Write,FileShare.Read)){}
                            var checkpoint=current with {destination=Folder+name,debug=sample.Debug};
                            Save(checkpoint,history);
                            current=checkpoint;
                            path=target;
                            size=0;
                        }
                        Guard(path);
                        var timer=Stopwatch.StartNew();
                        using(var output=new FileStream(path,FileMode.Open,FileAccess.Write,FileShare.Read,4096,true)){
                            DiagnosticExports.Verify(output.SafeFileHandle,path);
                            if(output.Length!=size)throw new IOException("Recording changed on disk.");
                            output.Position=size;
                            try{
                                await output.WriteAsync(data);
                                flushing=true;
                                flush(output);
                            }catch{
                                // Roll back this append before retry. If truncation fails,
                                // the length check prevents a duplicate on retry.
                                output.SetLength(size);
                                throw;
                            }
                        }
                        flushing=false;
                        size+=data.Length;
                        retained+=data.Length;
                        Interlocked.Exchange(ref usableBytes,free-data.Length);
                        current=current with {written=current.written+1,eventCount=current.eventCount+sample.Events,
                            bytesWritten=current.bytesWritten+data.Length,lastWriteUtc=sample.Utc};
                        if(queued!=null)samples.Reader.TryRead(out _);
                        else tail=null;
                        if(retryAfter!=0)DesktopTrace.Log("CONTEXT","Desktop recording","Storage recovered. Buffered samples are being written.");
                        retryAfter=0;
                        Report("Active","Recording host metrics, drives and diagnostic events.");
                        if(current.written==1||current.written%30==0||timer.ElapsedMilliseconds>=250)
                            DesktopTrace.Log("PERF","Desktop recording",$"Stored {current.written} samples. Latest write and flush",timer.Elapsed.TotalMilliseconds);
                    }
                    Interlocked.Exchange(ref pendingSince,0);
                }catch(Exception ex){
                    retryAfter=Environment.TickCount64+5000;
                    Report(ex is Blocked?"Blocked":"Failed",Failure(ex,flushing),ex is Blocked?"WARN":"ERROR");
                }
                if(stop){
                    int lost=tail==null?0:1;
                    while(samples.Reader.TryRead(out _))lost++;
                    if(lost>0){
                        Interlocked.Add(ref dropped,lost);
                        DesktopTrace.Log("ERROR","Desktop recording",$"Stopped with unavailable storage. {lost} buffered samples could not be written.");
                    }
                    var finished=Complete(current,lost>0||retryAfter!=0?"Failed":"Stopped",DateTime.UtcNow);
                    var prior=Prepend(finished);
                    string message=finished.outcome=="Failed"?health.Message:"Recording is off.";
                    try{
                        if(initialized)Save(null,prior);
                        else message+=" History unavailable.";
                    }catch(Exception ex){
                        message="Recording history could not be saved. "+Failure(ex,true);
                        prior=Prepend(finished with {outcome="Failed"});
                    }
                    if(prior[0].outcome=="Failed")Interlocked.Increment(ref failedStops);
                    history=prior;
                    Interlocked.Exchange(ref pendingSince,0);
                    Release();
                    current=null;
                    retryAfter=0;
                    Report("Off",message,prior[0].outcome=="Failed"?"ERROR":"CONTEXT");
                    if(final)break;
                    stops.Reader.TryRead(out _);
                    if(closing||Stopping)wake.Writer.TryWrite(true);
                }
            }
        }finally{Release();}
    }
}
