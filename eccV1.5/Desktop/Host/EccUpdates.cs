using System.Diagnostics;
using System.Text.Json;
using System.Net.Http;

namespace Ecc.Desktop;

internal sealed class EccUpdates(string root, CancellationToken shutdown,
    Func<TimeSpan,CancellationToken,Task>? delay=null) : EccUpdateDownload.IStagingProgress
{
    internal sealed record Snapshot(string channel="Stable", bool automatic=true, bool busy=false,
        string message="Loading preferences…", string version="", string notes="", bool error=false, bool ready=false,
        bool download=true, bool canDownload=false, DateTimeOffset? lastSuccess=null)
    {
        public CheckEntry[] history {get;init;}=[];
        public string badge => busy ? "Updating status…" : canDownload ? "Update available" :
            staged ? "Update ready" : "Updates";
        public bool staged {get;init;}
        public long? archiveBytes {get;init;}
        public long? expandedBytes {get;init;}
        // Status and reconnects describe the same check. Measure on the host,
        // independent of the browser's clock or the lifetime of a settings view.
        public int requestId {get;init;}
        internal long startedAt {get;init;}
        internal long finishedMs {get;init;}
        public long elapsedMs=>busy&&startedAt!=0?(long)Stopwatch.GetElapsedTime(startedAt).TotalMilliseconds:finishedMs;
    }
    internal sealed record CheckEntry(string channel,string version,string message,DateTimeOffset timestamp,bool error);
    private sealed record History(DateTimeOffset? lastSuccess,CheckEntry[] history);
    private const int HistoryLimit=12;
    private readonly object gate = new();
    private Snapshot state = new();
    private CancellationTokenSource? active;
    private int failures;
    private int started;
    private bool saving;
    internal Snapshot Status { get { lock(gate) return state; } }

    private string Preferences(string name="EccUpdates.json")
    {
        for(var directory=new DirectoryInfo(root);directory!=null;directory=directory.Parent)
            if(directory.LinkTarget!=null || directory.Exists && directory.Attributes.HasFlag(FileAttributes.ReparsePoint))
                throw new IOException("ECC update settings require a non-redirected installation.");
        if(!Directory.Exists(Path.Combine(root,"Config")))StorageInventory.CheckOwnership(root);
        var folder = Directory.CreateDirectory(Path.Combine(root,"Config"));
        var path = Path.Combine(folder.FullName,name);
        if(folder.Attributes.HasFlag(FileAttributes.ReparsePoint) || new FileInfo(path).LinkTarget != null)
            throw new IOException();
        return path;
    }

    private static void WriteJson<T>(string path,T value)
    {
        var root=Path.GetDirectoryName(Path.GetDirectoryName(path))??throw new InvalidDataException();
        StorageInventory.CheckOwnership(root);
        var temp=path+"."+Guid.NewGuid().ToString("N");
        try
        {
            File.WriteAllBytes(temp,JsonSerializer.SerializeToUtf8Bytes(value));
            StorageInventory.CheckOwnership(root);
            File.Move(temp,path,true);
        }
        finally { File.Delete(temp); }
    }

    private History ReadHistory()
    {
        try
        {
            var path=Preferences("EccUpdateHistory.json");
            if(File.Exists(path))
            {
                if(new FileInfo(path).Length>65536) throw new InvalidDataException();
                var saved=JsonSerializer.Deserialize<History>(File.ReadAllBytes(path));
                if(saved?.history is not {Length:<=HistoryLimit} || saved.history.Any(x=>
                    x is not {channel:"Stable" or "Beta",version:{Length:<=64},message:{Length:<=256}}))
                    throw new InvalidDataException();
                return saved;
            }
        }
        catch(Exception ex) { DesktopTrace.Log("ERROR","ECC Updates",$"Could not load check history ({ex.GetType().Name})."); }
        return new(null,[]);
    }

    internal void Start()
    {
        if(shutdown.IsCancellationRequested || Interlocked.Exchange(ref started,1)!=0) return;
        _ = Task.Run(ScheduleAsync,shutdown);
    }

    private async Task ScheduleAsync()
    {
        var saved=ReadHistory();
        try
        {
            var path = Preferences();
            var channel = "Stable";
            var automatic = true;
            var download = true;
            if(File.Exists(path))
            {
                if(new FileInfo(path).Length > 4096) throw new InvalidDataException();
                using var doc = JsonDocument.Parse(File.ReadAllBytes(path));
                channel = doc.RootElement.GetProperty("channel").GetString();
                automatic = doc.RootElement.GetProperty("automatic").GetBoolean();
                if(doc.RootElement.TryGetProperty("download",out var d)) download=d.GetBoolean();
                if(channel is not ("Stable" or "Beta")) throw new InvalidDataException();
            }
            lock(gate) state = new(channel,automatic,message:automatic?"Scheduled":"Automatic checks off",
                ready:true,download:download,lastSuccess:saved.lastSuccess){history=saved.history};
        }
        catch(Exception ex)
        {
            DesktopTrace.Log("ERROR","ECC Updates",$"Could not read preferences ({ex.GetType().Name}). Automatic checks paused.");
            lock(gate) state = new(automatic:false,message:"Check update preferences and save again.",error:true,
                ready:true,download:false,lastSuccess:saved.lastSuccess){history=saved.history};
        }
        try
        {
            Func<TimeSpan,CancellationToken,Task> wait=delay ?? Task.Delay;
            await wait(TimeSpan.FromSeconds(2),shutdown);
            while(!shutdown.IsCancellationRequested)
            {
                await Check(true);
                int n = Volatile.Read(ref failures);
                var interval=n==0 ? TimeSpan.FromHours(6) : TimeSpan.FromMinutes(Math.Min(360,15 << (n-1)));
                DesktopTrace.Log("DEBUG","ECC Updates",$"Scheduler waiting {interval.TotalMinutes} minutes after {n} consecutive failures.");
                await wait(interval,shutdown);
            }
        }
        catch(OperationCanceledException) when(shutdown.IsCancellationRequested) {}
    }

    internal Task SaveAsync(string? channel,bool automatic,bool download=true) => Task.Run(() =>
    {
        if(channel is not ("Stable" or "Beta")) throw new InvalidDataException();
        lock(gate)
        {
            if(!state.ready || saving || active!=null) throw new InvalidOperationException();
            saving=true;
        }
        try
        {
            WriteJson(Preferences(),new {channel,automatic,download});
            lock(gate) state=state with {channel=channel,automatic=automatic,download=download,error=false,
                message="Preferences saved",requestId=0,finishedMs=0,version=channel==state.channel?state.version:"",
                notes=channel==state.channel?state.notes:"",canDownload=channel==state.channel && state.canDownload,
                archiveBytes=channel==state.channel?state.archiveBytes:null,
                expandedBytes=channel==state.channel?state.expandedBytes:null,
                staged=channel==state.channel && state.staged};
            DesktopTrace.Log("CONTEXT","ECC Updates",$"Saved {channel} preferences. Automatic checks = {automatic}, downloads = {download}.");
        }
        finally { lock(gate) saving=false; }
    },shutdown);

    public void Report(string message) { lock(gate) state=state with {message=message}; }
    public void Verified(long archive,long expanded)
    {
        lock(gate)state=state with {archiveBytes=archive,expandedBytes=expanded};
    }
    internal void Cancel() { lock(gate) _=active?.CancelAsync(); }

    internal bool TryReserveHandoff(){
        lock(gate){
            if(!state.ready || saving || active!=null || storageReviews!=0 || shutdown.IsCancellationRequested)return false;
            saving=true;
            return true;
        }
    }
    internal void ReleaseHandoff(){lock(gate) saving=false;}

    // A review can outlive its profile read. Keep the entire scan out of the
    // package review and shutdown window, even while the profile gate is free.
    private int storageReviews;
    internal bool TryReserveStorageReview(){
        lock(gate){
            if(saving || shutdown.IsCancellationRequested)return false;
            storageReviews++;
            return true;
        }
    }
    internal void ReleaseStorageReview(){lock(gate)storageReviews--;}

    internal void Later()
    {
        lock(gate)
        {
            if(saving || active!=null || !state.canDownload) return;
            state=state with {canDownload=false,error=false,requestId=0,finishedMs=0,message="Download deferred until the next check."};
        }
        DesktopTrace.Log("CONTEXT","ECC Updates","Download deferred.");
    }
    private static int localRequestSequence;
    internal Task Check(bool scheduled=false,int requestId=0) => Begin(scheduled,false,requestId);
    internal Task Download(int requestId=0) => Begin(false,true,requestId);

    private Task Begin(bool scheduled,bool manualDownload,int requestId)
    {
        lock(gate)
        {
            if(!state.ready || saving || active!=null || shutdown.IsCancellationRequested || scheduled && !state.automatic
                || manualDownload && !state.canDownload)
                return Task.CompletedTask;
            active=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            var token=active.Token;
            var channel=state.channel;
            state=manualDownload ? state with {busy=true,error=false,message="Downloading…"} :
                state with {busy=true,error=false,canDownload=false,staged=false,message="Checking GitHub…",version="",notes="",archiveBytes=null,expandedBytes=null};
            // Keep the desktop request number. Scheduled and browser jobs have
            // no numeric caller ID, so use a bounded counter above ordinary UI IDs.
            if(requestId<=0)requestId=1_000_000_000+(Interlocked.Increment(ref localRequestSequence)&0x3fff_ffff);
            state=state with {requestId=requestId,startedAt=Stopwatch.GetTimestamp(),finishedMs=0};
            return Task.Run(()=>Run(channel,token,manualDownload,requestId));
        }
    }

    private async Task Stage(string version,CancellationToken token)
    {
        await EccUpdateDownload.StageAsync(root,version,version.Contains('-')?"Beta":"Stable",this,token);
        lock(gate) state=state with {canDownload=false,staged=true,message="Verified download saved. No files installed."};
    }

    private async Task Run(string channel,CancellationToken token,bool manualDownload,int requestId)
    {
        var start=Stopwatch.GetTimestamp();
        var area=$"ECC Updates · request {requestId}";
        var readingFeed=!manualDownload;
        DesktopTrace.Log("DEBUG",area,manualDownload?"Manual download requested.":$"Checking {channel} releases for ECC {EccReleaseFeed.Current}.");
        try
        {
            if(manualDownload)
            {
                await Stage(Status.version,token);
                DesktopTrace.Log("CONTEXT",area,Status.message);
                return;
            }
            var release=JsonSerializer.SerializeToElement(await EccReleaseFeed.CheckAsync(channel=="Beta",token));
            readingFeed=false;
            token.ThrowIfCancellationRequested();
            var version=release.GetProperty("version").GetString()!;
            var notes=release.GetProperty("notes").GetString()!;
            var available=release.GetProperty("available").GetBoolean();
            var packaged=available && release.GetProperty("packaged").GetBoolean();
            // Feed sizes inform the preview only. Staging enforces the signed length.
            long? size=packaged && release.TryGetProperty("archiveBytes",out var hint) &&
                hint.ValueKind==JsonValueKind.Number && hint.TryGetInt64(out var bytes) && bytes is >0 and <=(512L<<20)
                ? bytes : null;
            lock(gate) state=state with {version=version,notes=notes[..Math.Min(notes.Length,8192)],
                lastSuccess=DateTimeOffset.UtcNow,canDownload=packaged,archiveBytes=size};
            if(!available)
                Report(version==""?"No matching release found.":"No newer release found.");
            else if(!packaged)
                Report("Release announced without a complete update package.");
            else if(Status.download) await Stage(version,token);
            else Report("Update available for download.");
            failures=0;
            DesktopTrace.Log("CONTEXT",area,$"{channel} check finished. {Status.message}");
        }
        catch(OperationCanceledException) when(token.IsCancellationRequested)
        {
            Report(Status.canDownload?"Download cancelled.":"Check cancelled.");
            DesktopTrace.Log("CONTEXT",area,"Update cancelled. ECC files are unchanged.");
        }
        catch(Exception ex)
        {
            if(!manualDownload) failures=Math.Min(6,failures+1);
            var reason=ex switch {
                InvalidOperationException when typeof(EccUpdates).Assembly.GetManifestResourceInfo("Ecc.UpdatePublicKey.pem")==null
                    => "This build has no trusted release key. Download blocked.",
                HttpRequestException {StatusCode:System.Net.HttpStatusCode.Forbidden}
                    => "GitHub refused access (HTTP 403). Check release visibility or rate limits before retrying Updates.",
                HttpRequestException {StatusCode:System.Net.HttpStatusCode.TooManyRequests}
                    => "GitHub limited this request (HTTP 429). Wait before checking Updates again.",
                HttpRequestException {StatusCode:System.Net.HttpStatusCode.NotFound}
                    => "GitHub could not find the release or asset (HTTP 404). Check for updates again to refresh the release.",
                JsonException when readingFeed => "GitHub returned an invalid release list. No download started. Retry Check for updates later.",
                HttpRequestException or TimeoutException or OperationCanceledException => "GitHub unavailable or timed out. Retry later.",
                EccUpdateDownload.CapacityException capacity => capacity.Message,
                IOException => "Could not save update. Check folder access and free space.",
                _ => "Release verification failed. Check the publisher and package."
            };
            lock(gate) state=state with {message=reason,error=true};
            DesktopTrace.Log("CONTEXT",area,readingFeed?"The release check stopped before downloading. ECC remains installed.":"Staging stopped before installation. Check the verified download status in Updates.");
            DesktopTrace.Log("ERROR",area,$"{reason} ({ex.GetType().Name}) ECC continues unchanged.");
        }
        finally
        {
            if(!manualDownload)
            {
                var snapshot=Status;
                var entry=new CheckEntry(channel,snapshot.version,snapshot.message,DateTimeOffset.UtcNow,snapshot.error);
                var history=new History(snapshot.lastSuccess,[entry,..snapshot.history.Take(HistoryLimit-1)]);
                lock(gate) state=state with {history=history.history};
                try { WriteJson(Preferences("EccUpdateHistory.json"),history); }
                catch(Exception ex) { DesktopTrace.Log("ERROR",area,$"Could not save check history ({ex.GetType().Name})."); }
            }
            lock(gate) { active!.Dispose(); active=null; state=state with {busy=false,finishedMs=state.elapsedMs}; }
            DesktopTrace.Log("PERF",area,"Background release check and staging",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
    }
}
