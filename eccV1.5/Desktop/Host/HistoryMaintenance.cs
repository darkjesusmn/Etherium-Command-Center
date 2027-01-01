using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using static Ecc.Desktop.DiagnosticExports;

namespace Ecc.Desktop;

// The web view submits only a review ticket. It cannot nominate source paths.
internal sealed class HistoryMaintenance(string root)
{
    private readonly string source=Path.Combine(root,"Logs","Desktop");
    private readonly string destination=Path.Combine(root,"Exports");
    private readonly SemaphoreSlim gate=new(1,1);
    private static readonly Regex Journal=new(@"^Desktop-[0-9]{8}-[0-9]{9}-(?<pid>[0-9]+)-[0-9]{3,}\.log\z");
    private static readonly Regex Transcript=new(@"^console_[0-9]{8}_[0-9]{6}_[a-fA-F0-9]{32}\.log\z");
    private static readonly Regex ClassicLog=new(@"^(?:(?:program|bot)_[0-9]{8}(?:_[0-9]{6})?|console(?:_[0-9]{8}_[0-9]{6}_(?:startup(?:_[0-9]{3})?|[a-f0-9]{32}))?|crash-breadcrumbs)\.log\z");
    private static readonly Regex ClassicRec=new(@"^ecc-diagnostics-([0-9]{8}-[0-9]{6}-[1-9][0-9]*-[a-f0-9]{6})-([0-9]{3})\.jsonl\z");
    private sealed record Target(string File,string Entry,Identity Id,byte[] Hash,string? Session=null);
    private sealed record Skip(string entry,string reason);
    private sealed record Review(string Ticket,long Expires,List<Target> Targets,List<Skip> Skipped,int More,string Cursor,bool Classic=false);
    private Review? pending;
    // Only advance after a verified copy. Removed batches naturally leave the listing.
    private string? afterCopy;
    private string? afterClassicCopy;
    private const int Limit=1000;

    // The exclusive job owns this meter. Stage-local bytes count actual reads,
    // including revalidation, never bytes deleted or compressed output size.
    private sealed class Meter(Action<string,long,int,int> report)
    {
        private string phase="";
        private int done,total;
        private long bytes,next;
        internal void Begin(string name,int count=0)
        {
            phase=name;total=count;done=0;bytes=0;
            Send(true);
        }
        internal void Read(int count){bytes+=count;Send(false);}
        internal void Checked(){done++;Send(done==1||done==total);}
        internal void Send(bool force)
        {
            long now=Environment.TickCount64;
            if(!force&&now<next)return;
            next=now+200;
            // A closed or unresponsive observer must never repeat or abort a mutation.
            try{report(phase,bytes,done,total);}catch(Exception){}
        }
    }
    private Meter? progress;
    internal Task<object> RunAsync(string op,string? ticket,CancellationToken token)=>
        RunWithProgressAsync(op,ticket,token,null);

    internal async Task<object> RunWithProgressAsync(string op,string? ticket,CancellationToken token,
        Action<string,long,int,int>? report)
    {
        if(!await gate.WaitAsync(0))return Reply(false,"A history operation is already running.");
        progress=report==null?null:new Meter(report);
        var clock=Stopwatch.StartNew();
        var prior=pending;
        pending=null; // Consume the ticket even when the caller already cancelled.
        bool preview=op is "HistoryPreview" or "HistoryClassicPreview";
        bool classic=preview?op=="HistoryClassicPreview":prior?.Classic==true;
        try{
            if(!preview&&(op is not ("HistoryArchive" or "HistoryArchiveCopy" or "HistoryDelete" or "HistoryCancel")||
                prior==null||ticket!=prior.Ticket||Environment.TickCount64>=prior.Expires))
                return Reply(false,"The history review is invalid or expired. Preview again.");
            if(op=="HistoryCancel")return Reply(true,"History unchanged.");
            return await Task.Run(()=>{
                DesktopTrace.Log("DEBUG","History","Checking desktop ownership and recording status before accessing private history.");
                StorageInventory.CheckOwnership(root,checkExports:op is "HistoryArchive" or "HistoryArchiveCopy");
                Check(source);
                string rec=Path.Combine(source,"Recordings");
                Check(rec);
                string lockPath=Path.Combine(rec,".ecc-recording.lock");
                Check(lockPath);
                using var lease=Directory.Exists(rec)?new FileStream(lockPath,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None):null;
                string logs=Path.Combine(root,"Logs"),diagnostics=Path.Combine(logs,"Diagnostics");
                using var writers=classic?Lease(logs,"ecc-log-storage.lock"):null;
                using var recorder=classic?Lease(diagnostics,"ecc-rec-storage.lock"):null;
                return op switch{
                    "HistoryPreview"=>Inspect(token),
                    "HistoryClassicPreview"=>InspectClassic(writers==null?null:logs,recorder==null?null:diagnostics,token),
                    "HistoryDelete"=>Remove(prior!,token,null),
                    _=>Archive(prior!,token,op=="HistoryArchive")
                };
            },token);
        }catch(OperationCanceledException){
            return Unchanged("History operation cancelled before removal.");
        }catch(Exception ex){
            DesktopTrace.Log("DEBUG","History","History check failed ("+ex.GetType().Name+").");
            return Unchanged((classic?"Close Classic and stop recording. ":"Stop recording. ")+"Files changed or storage is unavailable. Check permissions and free space, then preview again.");
        }finally{
            progress=null;
            gate.Release();
            DesktopTrace.Log("PERF","History","Finished the local history request.",clock.Elapsed.TotalMilliseconds);
        }

        object Unchanged(string message)=>preview||prior==null?Reply(false,message):
            Retained(prior,message,null,"Not processed");
    }

    private static FileStream? Lease(string directory,string name)
    {
        string path=Path.Combine(directory,name);
        Check(path);
        if(!Directory.Exists(directory))return null;
        var stream=new FileStream(path,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
        try{Verify(stream.SafeFileHandle,path);return stream;}
        catch{stream.Dispose();throw;}
    }

    private static string Count(int n,string noun)=>$"{n} {noun}"+(n==1?"":"s");

    private static object Reply(bool ok,string message,Review? review=null,string? path=null,int removed=0,bool preview=false)
    {
        int skipped=review?.Skipped.Count??0;
        if(skipped>0)message+=$" Skipped {Count(skipped,"file")}.";
        if(review?.More>0)message+=$" {Count(review.More,"additional candidate")}. Review history again after this batch.";
        // GlobalSettings owns the one correlated terminal notice. Keep names
        // and reasons in the local response, never in shared alerts.
        return new {ok,message,ticket=preview?review?.Ticket:null,files=review?.Targets.Count??0,
            bytes=review?.Targets.Sum(t=>t.Id.Bytes)??0,items=review?.Targets.Select(t=>t.Entry).ToArray()??[],
            path,removed,skipped,skippedItems=review?.Skipped??[],more=review?.More??0};
    }

    private static object Retained(Review review,string message,Target? fault,string reason)
    {
        foreach(var t in review.Targets)
            review.Skipped.Add(new(t.Entry,fault==null||t==fault?reason:"Archive incomplete"));
        return Reply(false,message,review);
    }

    private byte[] Digest(Stream input,CancellationToken token,Stream? output=null)
    {
        using var hash=IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        byte[] buffer=new byte[65536];
        int n;
        while((n=input.Read(buffer))>0){
            token.ThrowIfCancellationRequested();
            hash.AppendData(buffer,0,n);
            output?.Write(buffer,0,n);
            progress?.Read(n);
        }
        return hash.GetHashAndReset();
    }

    private static bool SessionHeader(Stream stream,string session)
    {
        byte[] bytes=new byte[65536];
        int count=0,value;
        while(count<bytes.Length&&(value=stream.ReadByte())>=0&&value!=10)bytes[count++]=(byte)value;
        if(count==bytes.Length)return false;
        stream.Position=0;
        int offset=count>=3&&bytes[0]==239&&bytes[1]==187&&bytes[2]==191?3:0;
        using var json=System.Text.Json.JsonDocument.Parse(bytes.AsMemory(offset,count-offset));
        var item=json.RootElement;
        return item.ValueKind==System.Text.Json.JsonValueKind.Object&&
            item.TryGetProperty("event",out var kind)&&kind.ValueKind==System.Text.Json.JsonValueKind.String&&kind.GetString()=="session_start"&&
            item.TryGetProperty("session",out var id)&&id.ValueKind==System.Text.Json.JsonValueKind.String&&id.GetString()==session;
    }

    private object InspectClassic(string? logs,string? diagnostics,CancellationToken token)
    {
        progress?.Begin("Reviewing history");
        var files=new List<Target>();
        var skipped=new List<Skip>();
        int more=0;
        string cursor="";
        // A session must fit in a single batch. Review the header on its own
        // exclusive handle and keep it until all its tails have been removed.
        void InspectGroup(string key,string[] paths,string? session)
        {
            token.ThrowIfCancellationRequested();
            string Entry(string path)=>(session==null?"Classic/":"Classic/Diagnostics/")+Path.GetFileName(path);
            void Keep(string reason){foreach(var path in paths)skipped.Add(new(Entry(path),reason));}
            if(string.CompareOrdinal(key,afterClassicCopy)<=0){Keep("Earlier batch");return;}
            if(session!=null&&paths.Where((p,i)=>!p.EndsWith($"-{i+1:000}.jsonl",StringComparison.Ordinal)).Any()){
                Keep("Incomplete recording");return;
            }
            if(more>0||files.Count+paths.Length>Limit){more+=paths.Length;Keep("Later batch");return;}
            var batch=new List<Target>();
            try{
                foreach(string path in paths){
                    token.ThrowIfCancellationRequested();
                    Check(path);
                    using var input=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.None);
                    var id=Verify(input.SafeFileHandle,path);
                    if(session!=null&&batch.Count==0&&!SessionHeader(input,session)){Keep("Unverified recording");return;}
                    var hash=Digest(input,token);
                    if(Verify(input.SafeFileHandle,path)!=id)throw new IOException();
                    batch.Add(new(path,Entry(path),id,hash,session));
                    progress?.Checked();
                }
            }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or System.Text.Json.JsonException){
                Keep("Locked, changed or unverified");return;
            }
            batch.Reverse();
            files.AddRange(batch);
            cursor=key;
        }
        if(Directory.Exists(logs)){
            foreach(string path in Directory.EnumerateFiles(logs).Order(StringComparer.Ordinal)){
                token.ThrowIfCancellationRequested();
                var name=Path.GetFileName(path);
                if(ClassicLog.IsMatch(name))InspectGroup("0:"+name,[path],null);
            }
        }
        if(Directory.Exists(diagnostics)){
            var groups=new SortedDictionary<string,List<string>>(StringComparer.Ordinal);
            foreach(string path in Directory.EnumerateFiles(diagnostics)){
                token.ThrowIfCancellationRequested();
                var match=ClassicRec.Match(Path.GetFileName(path));
                if(!match.Success)continue;
                var session=match.Groups[1].Value;
                if(!groups.TryGetValue(session,out var list))groups.Add(session,list=[]);
                list.Add(path);
            }
            foreach(var pair in groups)
                InspectGroup("1:"+pair.Key,pair.Value.Order(StringComparer.Ordinal).ToArray(),pair.Key);
        }
        progress?.Send(true);
        token.ThrowIfCancellationRequested();
        if(files.Count==0&&afterClassicCopy!=null){
            afterClassicCopy=null;
            return InspectClassic(logs,diagnostics,token);
        }
        var review=new Review(Guid.NewGuid().ToString("N"),Environment.TickCount64+600000,files,skipped,more,cursor,true);
        if(files.Count>0)pending=review;
        return Reply(true,$"Reviewed {Count(files.Count,"inactive Classic file")}.",review,preview:files.Count>0);
    }

    private object Inspect(CancellationToken token)
    {
        progress?.Begin("Reviewing history");
        var files=new List<Target>();
        var skipped=new List<Skip>();
        int more=0;
        string cursor="";
        string[] folders=["","Recordings","RecordingArchive","Transcripts"];
        for(int i=0;i<folders.Length;i++){
            string folder=folders[i],dir=Path.Combine(source,folder);
            Check(dir);
            if(!Directory.Exists(dir))continue;
            foreach(string file in Directory.EnumerateFiles(dir).Order(StringComparer.Ordinal)){
                token.ThrowIfCancellationRequested();
                string name=Path.GetFileName(file);
                string entry=folder==""?name:folder+"/"+name;
                var log=Journal.Match(name);
                bool include=folder switch{
                    "Recordings" or "RecordingArchive"=>Segment.IsMatch(name),
                    "Transcripts"=>Transcript.IsMatch(name),
                    _=>log.Success&&int.TryParse(log.Groups["pid"].Value,out int pid)&&pid!=Environment.ProcessId
                };
                if(!include){skipped.Add(new(entry,"Active or protected"));continue;}
                string key=i+":"+name;
                if(string.CompareOrdinal(key,afterCopy)<=0){skipped.Add(new(entry,"Earlier batch"));continue;}
                if(files.Count>=Limit){more++;skipped.Add(new(entry,"Later batch"));continue;}
                try{
                    Check(file);
                    using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.None);
                    var id=Verify(stream.SafeFileHandle,file);
                    var hash=Digest(stream,token);
                    if(Verify(stream.SafeFileHandle,file)!=id)throw new IOException();
                    files.Add(new Target(file,entry,id,hash));
                    cursor=key;
                    progress?.Checked();
                }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){
                    skipped.Add(new(entry,"Locked, changed or unavailable"));
                }
            }
        }
        progress?.Send(true);
        token.ThrowIfCancellationRequested();
        if(files.Count==0&&afterCopy!=null){
            afterCopy=null;
            return Inspect(token);
        }
        var review=new Review(Guid.NewGuid().ToString("N"),Environment.TickCount64+600000,files,skipped,more,cursor);
        token.ThrowIfCancellationRequested();
        if(files.Count>0)pending=review;
        return Reply(true,$"Reviewed {Count(files.Count,"inactive file")}.",review,preview:files.Count>0);
    }

    private object Archive(Review review,CancellationToken token,bool removeOriginals)
    {
        progress?.Begin("Creating archive",review.Targets.Count);
        token.ThrowIfCancellationRequested();
        Check(destination);
        Directory.CreateDirectory(destination);
        Check(destination);
        string id=Guid.NewGuid().ToString("N");
        string stage=Path.Combine(destination,".ecc-private-"+id+".partial");
        string final=Path.Combine(destination,"Private-History-"+id+".zip");
        Identity? created=null;
        Target? reading=null;
        bool published=false,removing=false;
        try{
            using(var stored=new FileStream(stage,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None)){
                created=Verify(stored.SafeFileHandle,stage);
                using(var zip=new ZipArchive(stored,ZipArchiveMode.Create,true)){
                    foreach(var t in review.Targets){
                        token.ThrowIfCancellationRequested();
                        reading=t;
                        Check(t.File);
                        using var input=new FileStream(t.File,FileMode.Open,FileAccess.Read,FileShare.None);
                        using var entry=zip.CreateEntry(t.Entry,CompressionLevel.Fastest).Open();
                        if(Verify(input.SafeFileHandle,t.File)!=t.Id||!Digest(input,token,entry).SequenceEqual(t.Hash))
                            throw new IOException();
                        reading=null;
                        progress?.Checked();
                    }
                }
                stored.Flush(true);
                progress?.Begin("Checking archive",review.Targets.Count);
                VerifyArchive(stored,review,token);
            }
            Check(stage);
            StorageInventory.CheckOwnership(root);
            token.ThrowIfCancellationRequested();
            File.Move(stage,final);
            published=true;
            // Reopen the published file without write/delete sharing. Check the
            // actual bytes again after the rename before allowing any removal.
            Check(final);
            using var verified=new FileStream(final,FileMode.Open,FileAccess.Read,FileShare.Read);
            var actual=Verify(verified.SafeFileHandle,final);
            if(!SameFile(created,actual))throw new IOException();
            progress?.Begin("Checking saved ZIP",review.Targets.Count);
            VerifyArchive(verified,review,token);
            token.ThrowIfCancellationRequested();
            if(!removeOriginals){
                if(review.Classic)afterClassicCopy=review.More>0?review.Cursor:null;
                else afterCopy=review.More>0?review.Cursor:null;
                return Reply(true,$"Verified a private ZIP of {Count(review.Targets.Count,"file")} in Exports. All originals retained.",review,final);
            }
            DesktopTrace.Log("CONTEXT","History","Verified every archived byte. Rechecking each original on its exclusive handle.");
            removing=true;
            return Remove(review,token,final);
        }catch(Exception ex) when(!removing){
            string message=ex is OperationCanceledException?"Archive cancelled.":"Archive failed. Check locked or changed files and free space, then review again.";
            if(created!=null&&!Discard(published?final:stage,created))
                message+=" Check Exports for a private file that could not be safely cleared.";
            return Retained(review,message+" Originals retained.",reading,ex is OperationCanceledException?"Cancelled":"Locked, changed or unavailable");
        }
    }

    private void VerifyArchive(FileStream stored,Review review,CancellationToken token)
    {
        stored.Position=0;
        using var archive=new ZipArchive(stored,ZipArchiveMode.Read,true);
        if(archive.Entries.Count!=review.Targets.Count)throw new InvalidDataException();
        foreach(var t in review.Targets){
            token.ThrowIfCancellationRequested();
            var entry=archive.GetEntry(t.Entry);
            if(entry==null||entry.Length!=t.Id.Bytes)throw new InvalidDataException();
            using var input=entry.Open();
            if(!Digest(input,token).SequenceEqual(t.Hash))throw new InvalidDataException();
            progress?.Checked();
        }
    }

    private static bool SameFile(Identity a,Identity b)=>a.Volume==b.Volume&&a.Index==b.Index&&a.Created==b.Created;

    private bool Discard(string path,Identity expected)
    {
        try{
            StorageInventory.CheckOwnership(root);
            Check(path);
            using var handle=CreateFile(path,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
            if(handle.IsInvalid||!SameFile(expected,Verify(handle,path)))return false;
            int remove=1;
            return SetFileInformationByHandle(handle,4,ref remove,4);
        }catch(Exception){return false;}
    }

    private bool SessionIntact(Review review,Target first,CancellationToken token)
    {
        var expected=review.Targets.Where(x=>x.Session==first.Session).ToArray();
        string directory=Path.GetDirectoryName(first.File)!;
        Check(directory);
        int count=0;
        foreach(var path in Directory.EnumerateFiles(directory)){
            token.ThrowIfCancellationRequested();
            if(ClassicRec.Match(Path.GetFileName(path)).Groups[1].Value==first.Session)count++;
        }
        if(count!=expected.Length)return false;
        foreach(var t in expected){
            token.ThrowIfCancellationRequested();
            Check(t.File);
            using var input=new FileStream(t.File,FileMode.Open,FileAccess.Read,FileShare.None);
            if(Verify(input.SafeFileHandle,t.File)!=t.Id||!Digest(input,token).SequenceEqual(t.Hash))return false;
        }
        return true;
    }

    private object Remove(Review review,CancellationToken token,string? final)
    {
        progress?.Begin("Removing originals",review.Targets.Count);
        int removed=0;
        if(review.Classic)afterClassicCopy=null;
        else afterCopy=null;
        string? stopped=null;
        string? currentSession=null;
        bool preserve=false;
        foreach(var t in review.Targets){
            if(token.IsCancellationRequested)stopped="Cancelled";
            if(stopped!=null){review.Skipped.Add(new(t.Entry,stopped));continue;}
            int before=removed;
            try{
                if(t.Session!=null){
                    if(t.Session!=currentSession){
                        currentSession=t.Session;
                        preserve=!SessionIntact(review,t,token);
                    }
                    if(preserve){
                        review.Skipped.Add(new(t.Entry,"Recording changed, locked or incomplete"));continue;
                    }
                }
                Check(t.File);
                using var handle=CreateFile(t.File,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
                if(handle.IsInvalid){review.Skipped.Add(new(t.Entry,"Locked, missing or inaccessible"));continue;}
                using var stream=new FileStream(handle,FileAccess.Read);
                if(Verify(handle,t.File)!=t.Id||!Digest(stream,token).SequenceEqual(t.Hash)||Verify(handle,t.File)!=t.Id){
                    review.Skipped.Add(new(t.Entry,"Changed since review"));continue;
                }
                try{StorageInventory.CheckOwnership(root,checkExports:final!=null);}
                catch(Exception){
                    stopped="Ownership check failed";
                    review.Skipped.Add(new(t.Entry,stopped));continue;
                }
                // A late tail (even a new name outside the reviewed batch) needs
                // its 001 header. Check again while the header itself is pinned.
                if(t.Session!=null&&t.File.EndsWith("-001.jsonl",StringComparison.Ordinal)&&
                    Directory.EnumerateFiles(Path.GetDirectoryName(t.File)!).Any(path=>
                        path!=t.File&&ClassicRec.Match(Path.GetFileName(path)).Groups[1].Value==t.Session)){
                    review.Skipped.Add(new(t.Entry,"Recording still has segments"));continue;
                }
                token.ThrowIfCancellationRequested();
                int remove=1;
                if(SetFileInformationByHandle(handle,4,ref remove,4))removed++;
                else review.Skipped.Add(new(t.Entry,"Removal refused"));
            }catch(OperationCanceledException){review.Skipped.Add(new(t.Entry,"Cancelled"));}
            catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){
                review.Skipped.Add(new(t.Entry,"Changed or inaccessible"));
            }finally{
                if(t.Session!=null&&removed==before)preserve=true;
                progress?.Checked();
            }
        }
        var message=final==null?"No archive created.":"Verified private ZIP.";
        if(token.IsCancellationRequested&&removed<review.Targets.Count)message+=" Removal cancelled.";
        return Reply(removed==review.Targets.Count,$"{message} Removed {removed} of {Count(review.Targets.Count,"original")}.",review,final,removed);
    }
}
