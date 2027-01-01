using Microsoft.Win32.SafeHandles;
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

// Run only against the native host's own data root. The browser cannot choose
// a path, supply an export name or send back a list of cleanup targets.
internal sealed class DiagnosticExports(string root)
{
    private readonly SemaphoreSlim gate=new(1,1);
    private readonly string destination=Path.Combine(root,"Exports");
    private readonly string source=Path.Combine(root,"Logs","Desktop","Recordings");
    internal static readonly Regex Segment=new(@"^Performance-[0-9]{8}-[0-9]{9}-[a-f0-9]{32}\.jsonl\z");
    private static readonly Regex Staging=new(@"^\.ecc-(private|summary)-[a-f0-9]{32}\.partial\z");
    private static readonly Regex ProfileMetric=new(@"^profile\.[A-Z0-9]{1,12}\.(read|write|started|time|Valid|Unavailable|Baseline|Stopped|Stale|Ambiguous)\z");
    private static readonly Regex DriveMetric=new(@"^disk\.[A-Z]\.(read|write|busy|free|total|missing|ecc)\z");
    private sealed record Preview(string Ticket,DateTime Expires,Dictionary<string,Identity> Targets);
    private Preview? pending;
    internal async Task<object> RunAsync(string op,string? ticket,CancellationToken token,Action<long,int,int>? progress=null,
        int requestId=0,Action<string,string>? notify=null)
    {
        var sw=Stopwatch.StartNew();
        string label=op switch{
            "JournalExport"=>"Journal summary",
            "Private"=>"Private REC archive","Sanitized"=>"Sanitized REC summary","Replay"=>"Desktop REC replay",
            "Preview"=>"Preview export cleanup","Cleanup"=>"Clean export staging",_=>"Unknown diagnostics operation"};
        if(requestId>0)label+=" · request "+requestId;
        // Own the terminal notice here. Only fixed descriptions and reviewed
        // counts reach the alert, never the returned local path or cleanup ticket.
        void Failure(string message){
            if(notify!=null)notify(label,message);
            else DesktopTrace.Log("ERROR",label,message);
        }
        if(!await gate.WaitAsync(0)){
            const string busy="Another diagnostics operation is running. No changes made. Wait for it to finish and retry.";
            Failure(busy);
            return Reply(false,busy);
        }
        try{
            DesktopTrace.Log("DEBUG",label,"Checking desktop storage and file ownership on a background worker.");
            var result=await Task.Run(()=>{
                // Saved profiles can change after startup or a cleanup preview.
                // Even replay creates a recording lease, so validate before dispatch.
                StorageInventory.CheckOwnership(root);
                return op switch{
                    "JournalExport"=>ExportJournal(token),
                    "Private" or "Sanitized"=>Export(op=="Private",token,progress),
                    "Replay"=>Replay(token),
                    "Preview"=>Inspect(token),
                    "Cleanup"=>Clean(ticket,token),
                    _=>Reply(false,"Unknown diagnostics operation. Refresh settings before retrying.")
                };
            },token);
            if(result is Response {Alert: {} alert})Failure(alert);
            else DesktopTrace.Log("CONTEXT",label,result is Response done&&op!="JournalExport"?done.message:"Diagnostics request completed.");
            return result;
        }catch(OperationCanceledException){
            DesktopTrace.Log("CONTEXT",label,"Operation cancelled. No recording was removed.");
            return Reply(false,"Operation cancelled. No recording was removed.");
        }catch(Exception ex){
            if(op is "Cleanup" or "Preview")pending=null;
            string message=op=="JournalExport"?"Could not save the Journal summary. Check Exports permissions and free space.":
                ex is JsonException or InvalidDataException or DecoderFallbackException?
                (op=="Replay"?"Incomplete or invalid capture. Replay stopped. Check the newest recording before retrying.":
                    "Incomplete or invalid capture. No shared summary was published. Check the original recording before retrying."):
                "Storage access failed. Originals retained. Check recording ownership, local disk space and permissions.";
            Failure(message);
            return Reply(false,message);
        }finally{
            gate.Release();
            DesktopTrace.Log("PERF",label,"Finished the desktop storage request.",sw.Elapsed.TotalMilliseconds);
        }
    }

    // A read with no samples is a normal empty result. Keep alert policy out
    // of the serialized reply and independent of the text displayed by the UI.
    private sealed record Response(bool ok,string message,int files,long bytes,string? path,string? ticket){
        internal string? Alert {get;init;}
    }
    private static object Reply(bool ok,string message,int files=0,long bytes=0,string? path=null,string? ticket=null,
        bool quiet=false,string? alert=null)
        =>new Response(ok,message,files,bytes,path,ticket){Alert=ok||quiet?null:alert??message};

    internal static void Check(string path)
    {
        if(!Path.IsPathFullyQualified(path)||path.StartsWith(@"\\")||new DriveInfo(Path.GetPathRoot(path)!).DriveType!=DriveType.Fixed)
            throw new IOException();
        for(string? p=path;p!=null;p=Path.GetDirectoryName(p)){
            try{if(File.GetAttributes(p).HasFlag(FileAttributes.ReparsePoint))throw new IOException();}
            catch(FileNotFoundException){}
            catch(DirectoryNotFoundException){}
        }
    }

    private object ExportJournal(CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        Check(destination);
        Directory.CreateDirectory(destination);
        Check(destination);
        var id=Guid.NewGuid().ToString("N");
        var stage=Path.Combine(destination,".ecc-summary-"+id+".partial");
        var name="ECC-Journal-"+id+".json";
        var final=Path.Combine(destination,name);
        bool staged=false;
        try{
            long bytes;
            using(var file=new FileStream(stage,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                staged=true;
                JsonSerializer.Serialize(file,DesktopTrace.JournalSummary());
                file.Flush(true);
                bytes=file.Length;
            }
            token.ThrowIfCancellationRequested();
            Check(stage);
            File.Move(stage,final);
            staged=false;
            return Reply(true,"Saved counts and times to Exports/"+name,1,bytes,final);
        }finally{
            if(staged){
                try{Check(stage);File.Delete(stage);}
                catch(Exception ex){DesktopTrace.Log("ERROR","Journal summary","Staging cleanup failed ("+ex.GetType().Name+"). Use Clean failed exports.");}
            }
        }
    }

    private object Replay(CancellationToken token)
    {
        Check(source);
        if(!Directory.Exists(source))return Reply(false,"No desktop recordings found.",quiet:true);
        string lockPath=Path.Combine(source,".ecc-recording.lock");
        Check(lockPath);
        using var lease=new FileStream(lockPath,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
        string? latest=null;
        foreach(var file in Directory.EnumerateFiles(source)){
            token.ThrowIfCancellationRequested();
            if(Segment.IsMatch(Path.GetFileName(file))&&string.CompareOrdinal(file,latest)>0)latest=file;
        }
        if(latest==null)return Reply(false,"No desktop recordings found.",quiet:true);
        Check(latest);
        using var input=new FileStream(latest,FileMode.Open,FileAccess.Read,FileShare.Read);
        var identity=Verify(input.SafeFileHandle,latest);
        // The writer and crash recovery commit rows only through the LF.
        // A parseable object at EOF may still be an interrupted append.
        if(input.Length==0)throw new InvalidDataException();
        input.Seek(-1,SeekOrigin.End);
        if(input.ReadByte()!='\n')throw new InvalidDataException();
        const int window=2*1024*1024;
        if(input.Length>window){
            // Include the preceding byte when checking for a partial first row.
            // If it is LF, the first row in the window is already complete.
            input.Seek(-window-1,SeekOrigin.End);
            int b;
            while((b=input.ReadByte())!=-1&&b!=10)token.ThrowIfCancellationRequested();
        }else input.Position=0;
        using var reader=new StreamReader(input,new UTF8Encoding(false,true));
        var frames=new Queue<Dictionary<string,object>>();
        while(reader.ReadLine() is string line){
            token.ThrowIfCancellationRequested();
            if(line.Length>1048576)throw new InvalidDataException();
            using var doc=JsonDocument.Parse(line);
            var sample=doc.RootElement;
            var frame=new Dictionary<string,object>{{"utc",sample.GetProperty("utc").GetDateTime()}};
            foreach(var item in sample.EnumerateObject()){
                if(item.Name is not ("cpu" or "ram" or "profiles.truncated" or "journal.errors" or "journal.warnings" or "queueDrops")&&
                   !ProfileMetric.IsMatch(item.Name)&&!DriveMetric.IsMatch(item.Name))continue;
                if(item.Value.ValueKind==JsonValueKind.Number&&item.Value.TryGetDouble(out var n)&&double.IsFinite(n))
                    frame[item.Name]=n;
            }
            if(frames.Count==60)frames.Dequeue();
            frames.Enqueue(frame);
        }
        if(identity!=Verify(input.SafeFileHandle,latest))throw new IOException();
        if(frames.Count==0)return Reply(false,"No complete samples in the newest segment.",quiet:true);
        return new {ok=true,message="Recorded samples from the newest segment. Drive and profile rates in MiB/s. Missing readings are unknown.",frames};
    }

    private object Export(bool original,CancellationToken token,Action<long,int,int>? progress)
    {
        Check(source);
        if(!Directory.Exists(source))return Reply(false,"No desktop recordings found.",quiet:true);
        string lockPath=Path.Combine(source,".ecc-recording.lock");
        Check(lockPath);
        FileStream recordingLock;
        try{recordingLock=new FileStream(lockPath,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);}
        catch(IOException ex) when(original && (ex.HResult&0xffff) is 32 or 33){
            // Only a sharing violation on this lock proves the recording store is busy.
            return Reply(false,"Stop REC, save settings and wait for other recording operations to finish before retrying the private archive.",
                alert:"Recording lock in use (IOException). No archive created. Originals retained. Retry after recording and other exports finish.");
        }
        using var lease=recordingLock;
        var segments=Directory.EnumerateFiles(source).Where(file=>{
            token.ThrowIfCancellationRequested();
            return Segment.IsMatch(Path.GetFileName(file));
        }).Order().ToArray();
        if(segments.Length==0)return Reply(false,"No desktop recordings found.",quiet:true);
        Check(destination);
        Directory.CreateDirectory(destination);
        Check(destination);
        var id=Guid.NewGuid().ToString("N");
        var stage=Path.Combine(destination,".ecc-"+(original?"private":"summary")+"-"+id+".partial");
        var final=Path.Combine(destination,(original?"Private-REC-":"Summary-REC-")+id+(original?".zip":".json"));
        var summary=new Summary();
        long bytes;
        bool staged=false;
        long consumed=0;
        int done=0;
        var cadence=Stopwatch.StartNew();
        bool first=true;
        void Report(long position){
            if(progress==null||(!first&&cadence.ElapsedMilliseconds<150))return;
            first=false;
            progress(consumed+position,done,segments.Length);
            cadence.Restart();
        }
        try{
        progress?.Invoke(0,0,segments.Length);
        token.ThrowIfCancellationRequested();
        StorageInventory.CheckOwnership(root);
        using(var output=new FileStream(stage,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
            staged=true;
            using(var archive=original?new ZipArchive(output,ZipArchiveMode.Create,true):null){
                foreach(string file in segments){
                    token.ThrowIfCancellationRequested();
                    Check(file);
                    using var input=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.Read);
                    var identity=Verify(input.SafeFileHandle,file);
                    if(archive!=null){
                        using var entry=archive.CreateEntry(Path.GetFileName(file),CompressionLevel.Fastest).Open();
                        var buffer=new byte[81920];
                        int n;
                        while((n=input.Read(buffer))!=0){token.ThrowIfCancellationRequested();entry.Write(buffer,0,n);Report(input.Position);}
                    }else summary.Read(input,token,Report);
                    if(identity!=Verify(input.SafeFileHandle,file))throw new IOException();
                    consumed+=input.Position;
                    if(++done%16==0)DesktopTrace.Log("CONTEXT","Desktop diagnostics",$"Processed {done} of {segments.Length} recording segments.");
                }
            }
            progress?.Invoke(consumed,done,segments.Length);
            token.ThrowIfCancellationRequested();
            StorageInventory.CheckOwnership(root);
            if(!original)summary.Save(output,segments.Length);
            output.Flush(true);
            bytes=output.Length;
        }
        token.ThrowIfCancellationRequested();
        Check(stage);
        File.Move(stage,final);
        staged=false;
        }finally{
            if(staged){
                try{Check(stage);File.Delete(stage);}
                catch(Exception ex){DesktopTrace.Log("ERROR","Desktop diagnostics",$"Staging cleanup failed ({ex.GetType().Name}). Use Clean failed exports.");}
            }
        }
        return Reply(true,original?"Private archive saved. Contains original bytes. Keep private.":
            "Numeric summary saved. Names, timestamps, paths, text and unrecognized metrics omitted. Review before sharing.",segments.Length,bytes,final);
    }

    private sealed class Summary
    {
        private readonly Dictionary<string,(long count,double sum)> stats=new();
        private long samples,diagnosticEvents;
        internal void Read(Stream input,CancellationToken token,Action<long> report)
        {
            using var reader=new StreamReader(input,new UTF8Encoding(false,true),leaveOpen:true);
            var buffer=new char[8192];
            var line=new StringBuilder();
            bool completeRow=false;
            int n;
            while((n=reader.Read(buffer,0,buffer.Length))!=0){
                token.ThrowIfCancellationRequested();
                report(input.Position);
                int start=0;
                for(int i=0;i<n;i++){
                    if(buffer[i]!='\n')continue;
                    line.Append(buffer,start,i-start);
                    Parse(line.ToString().TrimEnd('\r'));
                    completeRow=true;
                    line.Clear();
                    start=i+1;
                }
                line.Append(buffer,start,n-start);
                if(line.Length>1048576)throw new InvalidDataException();
            }
            // Validate each segment, even when earlier segments already
            // yielded usable counts. The private archive preserves raw bytes.
            if(!completeRow||line.Length>0)throw new InvalidDataException();
            void Parse(string row){
                if(row.Length>1048576)throw new InvalidDataException();
                using var document=JsonDocument.Parse(row);
                var obj=document.RootElement;
                if(obj.ValueKind!=JsonValueKind.Object||!obj.TryGetProperty("utc",out var stamp)||
                   stamp.ValueKind!=JsonValueKind.String||!stamp.TryGetDateTime(out _))throw new InvalidDataException();
                // A short session may end before a hardware sample. Count verified
                // event shapes without copying any names, messages or identifiers.
                if(obj.TryGetProperty("journal.events",out var events)&&events.ValueKind==JsonValueKind.Array){
                    foreach(var item in events.EnumerateArray()){
                        if(item.ValueKind==JsonValueKind.Object&&item.TryGetProperty("level",out var level)&&
                           level.ValueKind==JsonValueKind.String&&level.GetString() is "DEBUG" or "CONTEXT" or "PERF" or "WARN" or "ERROR" &&
                           item.TryGetProperty("time",out var time)&&time.ValueKind==JsonValueKind.Number&&time.TryGetInt64(out _)&&
                           item.TryGetProperty("detail",out var detail)&&detail.ValueKind==JsonValueKind.String)diagnosticEvents++;
                    }
                }
                bool measured=false;
                foreach(var value in obj.EnumerateObject()){
                    var name=value.Name;
                    if(ProfileMetric.IsMatch(name)||DriveMetric.IsMatch(name)){
                        string direction=name[(name.LastIndexOf('.')+1)..];
                        if(direction is not ("read" or "write"))continue;
                        name=(name.StartsWith("profile.",StringComparison.Ordinal)?"profile.":"drive.")+direction;
                    }else if(name is not ("cpu" or "gpu" or "ram" or "vram" or "cpuTemp" or "gpuTemp"))continue;
                    if(value.Value.ValueKind!=JsonValueKind.Number||!value.Value.TryGetDouble(out var number)||
                       !double.IsFinite(number)||number is <-273 or >1048576)throw new InvalidDataException();
                    var old=stats.GetValueOrDefault(name);
                    stats[name]=(old.count+1,old.sum+number);
                    measured=true;
                }
                if(measured)samples++;
            }
        }
        internal void Save(Stream output,int segments)
        {
            if(stats.Count==0&&diagnosticEvents==0)throw new InvalidDataException();
            var metrics=stats.ToDictionary(item=>item.Key,item=>new{samples=item.Value.count,average=Math.Round(item.Value.sum/item.Value.count,1)});
            JsonSerializer.Serialize(output,new{segments,samples,diagnosticEvents,metrics,units="CPU/GPU percent, RAM/VRAM GiB, temperatures Celsius, drive and profile MiB/s per available reading"});
        }
    }

    // Desktop equivalent of Modules/LogMaintenance.cs. Retain all logs, REC
    // files, reports and completed exports. Only old failed stages qualify.
    private object Inspect(CancellationToken token)
    {
        pending=null;
        Check(destination);
        var targets=new Dictionary<string,Identity>();
        int skipped=0;
        if(Directory.Exists(destination))foreach(var file in Directory.EnumerateFiles(destination)){
            token.ThrowIfCancellationRequested();
            if(!Staging.IsMatch(Path.GetFileName(file))){skipped++;continue;}
            try{
                Check(file);
                using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.Read);
                var id=Verify(stream.SafeFileHandle,file);
                if(id.Written>DateTime.UtcNow.AddDays(-1).ToFileTimeUtc()){skipped++;continue;}
                targets.Add(file,id);
            }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){skipped++;}
        }
        if(targets.Count==0)return Reply(true,$"No abandoned export stages older than 24 hours. Skipped {skipped} files.");
        pending=new Preview(Guid.NewGuid().ToString("N"),DateTime.UtcNow.AddMinutes(10),targets);
        return Reply(true,$"Only failed export stages older than 24 hours qualify. Skipped {skipped} files. All logs, recordings, reports and complete exports remain.",targets.Count,targets.Values.Sum(id=>id.Bytes),destination,pending.Ticket);
    }

    private object Clean(string? ticket,CancellationToken token)
    {
        var review=pending;
        pending=null;
        if(review==null||review.Ticket!=ticket||review.Expires<DateTime.UtcNow)
            return Reply(false,"Preview cleanup again before confirming.");
        int count=0;
        long bytes=0;
        foreach(var (file,expected) in review.Targets){
            if(token.IsCancellationRequested)break;
            StorageInventory.CheckOwnership(root);
            try{
                Check(file);
                using var handle=CreateFile(file,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
                if(handle.IsInvalid||Verify(handle,file)!=expected)continue;
                int remove=1;
                if(!SetFileInformationByHandle(handle,4,ref remove,4))continue;
                bytes+=expected.Bytes;
                count++;
            }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){}
        }
        var total=review.Targets.Count;
        return Reply(count==total,$"Removed {count} of {total} reviewed export stages. Changed, locked or unprocessed files retained.",count,bytes,
            quiet:token.IsCancellationRequested,alert:"Some export stages changed or could not be removed. Unprocessed files retained. Preview cleanup again before retrying.");
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Info
    {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME Created,Accessed,Written;
        public uint Volume,High,Low,Links,IndexHigh,IndexLow;
    }
    internal sealed record Identity(uint Volume,long Index,long Created,long Written,long Bytes);
    internal static Identity Verify(SafeFileHandle handle,string file)
    {
        if(!GetFileInformationByHandle(handle,out var data)||data.Links!=1||
          (data.Attributes&(uint)(FileAttributes.Directory|FileAttributes.ReparsePoint))!=0)throw new IOException();
        VerifyFinalPath(handle,file);
        static long Time(System.Runtime.InteropServices.ComTypes.FILETIME time)=>((long)time.dwHighDateTime<<32)|(uint)time.dwLowDateTime;
        return new Identity(data.Volume,((long)data.IndexHigh<<32)|data.IndexLow,Time(data.Created),Time(data.Written),((long)data.High<<32)|data.Low);
    }
    internal static void VerifyFinalPath(SafeFileHandle handle,string file)
    {
        // Compare the opened handle to the expected local name, including
        // the extended prefix and space for the terminating NUL.
        var expected=@"\\?\"+Path.GetFullPath(file);
        var buffer=new StringBuilder(expected.Length+1);
        var count=GetFinalPathNameByHandle(handle,buffer,(uint)buffer.Capacity,0);
        if(count==0||count>=buffer.Capacity||!string.Equals(buffer.ToString(),expected,StringComparison.OrdinalIgnoreCase))
            throw new IOException();
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] internal static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint creation,uint flags,IntPtr template);
    [DllImport("kernel32.dll")] private static extern bool GetFileInformationByHandle(SafeFileHandle handle,out Info info);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] private static extern uint GetFinalPathNameByHandle(SafeFileHandle handle,StringBuilder path,uint size,uint flags);
    [DllImport("kernel32.dll")] internal static extern bool SetFileInformationByHandle(SafeFileHandle handle,int kind,ref int remove,uint bytes);
}
