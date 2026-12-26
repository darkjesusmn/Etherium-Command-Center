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
    private sealed record Target(string File,string Entry,Identity Id,byte[] Hash);
    private sealed record Review(string Ticket,long Expires,List<Target> Targets,int Skipped);
    private Review? pending;
    private const int Limit=1000;

    internal async Task<object> RunAsync(string op,string? ticket,CancellationToken token)
    {
        if(!await gate.WaitAsync(0))return Reply(false,"A history operation is already running.");
        var clock=Stopwatch.StartNew();
        try{
            return await Task.Run(()=>{
                DesktopTrace.Log("DEBUG","History","Checking desktop ownership and recording status before accessing private history.");
                var prior=pending;
                pending=null;
                if(op!="HistoryPreview"&&(op!="HistoryArchive"||prior==null||ticket!=prior.Ticket||Environment.TickCount64>=prior.Expires))
                    return Reply(false,"The history review is invalid or expired. Preview again.");
                Check(source);
                string rec=Path.Combine(source,"Recordings");
                Check(rec);
                string lockPath=Path.Combine(rec,".ecc-recording.lock");
                Check(lockPath);
                using var lease=Directory.Exists(rec)?new FileStream(lockPath,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None):null;
                return op=="HistoryPreview"?Inspect(token):Archive(prior!,token);
            },token);
        }catch(OperationCanceledException){
            return Reply(false,"History operation cancelled before cleanup.");
        }catch(Exception ex){
            DesktopTrace.Log("ERROR","History","Private archive or ownership verification failed ("+ex.GetType().Name+").");
            return Reply(false,"Files changed or storage is unavailable. Stop recording, check permissions and free space, then preview again.");
        }finally{
            gate.Release();
            DesktopTrace.Log("PERF","History","Finished the local history request.",clock.Elapsed.TotalMilliseconds);
        }
    }

    private static object Reply(bool ok,string message,Review? review=null,string? path=null,int removed=0)
    {
        DesktopTrace.Log(ok?"CONTEXT":"WARN","History",message);
        return new {ok,message,ticket=path==null?review?.Ticket:null,files=review?.Targets.Count??0,
            bytes=review?.Targets.Sum(t=>t.Id.Bytes)??0,items=review?.Targets.Select(t=>t.Entry).ToArray()??[],
            path,removed,skipped=(review?.Skipped??0)+(path!=null?review!.Targets.Count-removed:0)};
    }

    private static byte[] Digest(Stream input,CancellationToken token,Stream? output=null)
    {
        using var hash=IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        byte[] buffer=new byte[65536];
        int n;
        while((n=input.Read(buffer))>0){
            token.ThrowIfCancellationRequested();
            hash.AppendData(buffer,0,n);
            output?.Write(buffer,0,n);
        }
        return hash.GetHashAndReset();
    }

    private object Inspect(CancellationToken token)
    {
        var files=new List<Target>();
        int skipped=0;
        foreach(string folder in new[]{"","Recordings","RecordingArchive","Transcripts"}){
            string dir=Path.Combine(source,folder);
            Check(dir);
            if(!Directory.Exists(dir))continue;
            foreach(string file in Directory.EnumerateFiles(dir)){
                token.ThrowIfCancellationRequested();
                string name=Path.GetFileName(file);
                var log=Journal.Match(name);
                bool include=folder switch{
                    "Recordings" or "RecordingArchive"=>Segment.IsMatch(name),
                    "Transcripts"=>Transcript.IsMatch(name),
                    _=>log.Success&&int.TryParse(log.Groups["pid"].Value,out int pid)&&pid!=Environment.ProcessId
                };
                if(!include||files.Count>=Limit){skipped++;continue;}
                try{
                    Check(file);
                    using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.None);
                    var id=Verify(stream.SafeFileHandle,file);
                    var hash=Digest(stream,token);
                    if(Verify(stream.SafeFileHandle,file)!=id)throw new IOException();
                    files.Add(new Target(file,folder==""?name:folder+"/"+name,id,hash));
                }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){skipped++;}
            }
        }
        var review=new Review(Guid.NewGuid().ToString("N"),Environment.TickCount64+600000,files,skipped);
        if(files.Count>0)pending=review;
        return Reply(true,$"Reviewed {files.Count} inactive files. Skipped {skipped} active, protected or additional files. A private archive is verified before originals are removed.",review);
    }

    private object Archive(Review review,CancellationToken token)
    {
        Check(destination);
        Directory.CreateDirectory(destination);
        Check(destination);
        string id=Guid.NewGuid().ToString("N");
        string stage=Path.Combine(destination,".ecc-private-"+id+".partial");
        string final=Path.Combine(destination,"Private-History-"+id+".zip");
        using(var output=new FileStream(stage,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
            using(var zip=new ZipArchive(output,ZipArchiveMode.Create,true)){
                foreach(var t in review.Targets){
                    token.ThrowIfCancellationRequested();
                    Check(t.File);
                    using var input=new FileStream(t.File,FileMode.Open,FileAccess.Read,FileShare.None);
                    using var entry=zip.CreateEntry(t.Entry,CompressionLevel.Fastest).Open();
                    if(Verify(input.SafeFileHandle,t.File)!=t.Id||!Digest(input,token,entry).SequenceEqual(t.Hash))
                        throw new IOException();
                }
            }
            output.Flush(true);
        }
        Check(stage);
        File.Move(stage,final);
        // Keep the verified ZIP open without write/delete sharing through cleanup.
        Check(final);
        using var stored=new FileStream(final,FileMode.Open,FileAccess.Read,FileShare.Read);
        Verify(stored.SafeFileHandle,final);
        using var archive=new ZipArchive(stored,ZipArchiveMode.Read);
        if(archive.Entries.Count!=review.Targets.Count)throw new InvalidDataException();
        foreach(var t in review.Targets){
            token.ThrowIfCancellationRequested();
            var entry=archive.GetEntry(t.Entry);
            if(entry==null||entry.Length!=t.Id.Bytes)throw new InvalidDataException();
            using var input=entry.Open();
            if(!Digest(input,token).SequenceEqual(t.Hash))throw new InvalidDataException();
        }
        DesktopTrace.Log("CONTEXT","History","Verified every archived byte. Rechecking each original on its exclusive handle.");
        int removed=0;
        foreach(var t in review.Targets){
            if(token.IsCancellationRequested)break;
            try{
                Check(t.File);
                using var handle=CreateFile(t.File,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
                if(handle.IsInvalid||Verify(handle,t.File)!=t.Id)continue;
                using var stream=new FileStream(handle,FileAccess.Read);
                if(!Digest(stream,token).SequenceEqual(t.Hash)||Verify(handle,t.File)!=t.Id)continue;
                token.ThrowIfCancellationRequested();
                int remove=1;
                if(SetFileInformationByHandle(handle,4,ref remove,4))removed++;
            }catch(OperationCanceledException){break;}
            catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){}
        }
        return Reply(removed==review.Targets.Count,$"Verified private ZIP. Removed {removed} of {review.Targets.Count} originals. Changed or locked files retained.",review,final,removed);
    }
}
