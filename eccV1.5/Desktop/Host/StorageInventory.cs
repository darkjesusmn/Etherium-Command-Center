using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace Ecc.Desktop;

// The host supplies its own root. A review takes no caller paths, opens no user
// files and grants no cleanup authority. Counts are per path, not physical clusters.
internal sealed partial class StorageInventory
{
    private readonly SemaphoreSlim gate=new(1,1);
    internal sealed record Category(string label,string owner,string retention,string recovery,
        bool replaceable,long bytes,long files);
    internal sealed record Report(bool complete,string message,long usedBytes,long freeBytes,long availableBytes,
        long totalBytes,long logicalBytes,long files,long skipped,bool pending,long downloadBytes,
        bool archiveKnown,bool staged,long? peakBytes,long cacheBytes,Category[] categories)
    {
        public bool ok=>true;
        public GameReport? games {get;init;}
    }

    // Same allowance as J.4. Count both the complete backup and the rehearsal,
    // plus two payload copies and a fixed cushion. Until verification finishes
    // the upper bound is the expansion limit enforced by the package verifier.
    internal static long InstallBudget(long installed,long entries,long expanded)=>
        checked(2*installed+8192*entries+2*expanded+(128L<<20));

    internal static HashSet<string> ReadManaged()
    {
        using var source=typeof(StorageInventory).Assembly.GetManifestResourceStream("Ecc.UpdateFiles.txt")
            ?? throw new InvalidDataException();
        using var reader=new StreamReader(source);
        var paths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while(reader.ReadLine() is {} path)
            if(path.Length==0||!paths.Add(path))throw new InvalidDataException();
        if(paths.Count==0)throw new InvalidDataException();
        return paths;
    }

    // Pin each directory while enumerating its children. Open the entry itself
    // so a junction substituted after enumeration never becomes a traversal root.
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
    private static extern SafeFileHandle CreateFile(string path,uint access,FileShare share,
        IntPtr security,FileMode mode,uint flags,IntPtr template);
    [DllImport("kernel32.dll",SetLastError=true)]
    private static extern bool GetFileInformationByHandleEx(SafeFileHandle handle,int infoClass,
        out TagInfo info,uint length);
    [StructLayout(LayoutKind.Sequential)]
    private struct TagInfo {public FileAttributes Attributes;public uint Tag;}
    private static SafeFileHandle Pin(string path)
    {
        const uint backupSemantics=0x02000000,openReparsePoint=0x00200000;
        var handle=CreateFile(path,0x80,FileShare.ReadWrite,IntPtr.Zero,FileMode.Open,
            backupSemantics|openReparsePoint,IntPtr.Zero);
        if(!handle.IsInvalid&&GetFileInformationByHandleEx(handle,9,out var info,8)&&
            (info.Attributes&(FileAttributes.Directory|FileAttributes.ReparsePoint))==FileAttributes.Directory)
            return handle;
        handle.Dispose();
        throw new IOException("A storage directory could not be held safely.");
    }

    internal static Report Scan(string root,long? archiveBytes,bool staged,CancellationToken token,long? expandedBytes=null)
    {
        token.ThrowIfCancellationRequested();
        if(!Path.IsPathFullyQualified(root)||!char.IsAsciiLetter(root[0])||root[1]!=':')
            throw new InvalidDataException();
        var directory=new DirectoryInfo(root);
        var drive=new DriveInfo(directory.Root.FullName);
        if(drive.DriveType!=DriveType.Fixed||directory.Parent==null)throw new InvalidDataException();
        var managed=ReadManaged();
        var counts=StoragePolicy.Rules.ToDictionary(r=>r.Id,r=>(Bytes:0L,Files:0L));
        long files=0,logical=0,installed=0,entries=0,skipped=0;
        bool pending=false;
        var options=new EnumerationOptions{AttributesToSkip=0,IgnoreInaccessible=false,RecurseSubdirectories=false};
        const StringComparison ci=StringComparison.OrdinalIgnoreCase;

        void Visit(DirectoryInfo dir,string prefix,bool snapshot,int depth)
        {
            token.ThrowIfCancellationRequested();
            if(depth>128){skipped++;return;}
            using var held=Pin(dir.FullName);
            foreach(var item in dir.EnumerateFileSystemInfos("*",options))
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    string path=prefix+item.Name;
                    if(path.Equals("Backups/EccUpdates/Pending.txt",ci))pending=true;
                    if((item.Attributes&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0){
                        skipped++;
                        continue;
                    }
                    // The storage report still accounts for excluded game data.
                    // Only the recovery-space forecast uses the updater's scope.
                    bool include=snapshot&&UpdateHandoff.SnapshotEntry(path,item is DirectoryInfo);
                    if(item is DirectoryInfo child){
                        if(include)entries++;
                        Visit(child,path+"/",include,depth+1);
                        continue;
                    }
                    var bytes=((FileInfo)item).Length;
                    var id=StoragePolicy.Classify(path,managed.Contains(path)).Id;
                    var current=counts[id];
                    counts[id]=(checked(current.Bytes+bytes),current.Files+1);
                    logical=checked(logical+bytes);
                    files++;
                    if(include){installed=checked(installed+bytes);entries++;}
                }
                catch(Exception ex) when(ex is IOException or UnauthorizedAccessException){skipped++;}
            }
        }

        // Check from the volume down. Never probe children through a linked ancestor.
        var pins=new Stack<SafeFileHandle>();
        try{
            HoldParents(directory,pins);
            Visit(directory,"",true,0);
        }finally{while(pins.TryPop(out var pin))pin.Dispose();}
        token.ThrowIfCancellationRequested();
        var total=drive.TotalSize;
        var free=drive.TotalFreeSpace;
        var available=drive.AvailableFreeSpace;
        var categories=StoragePolicy.Rules.Select(r=>new Category(r.Label,r.Owner,r.Retention,r.Recovery,
            r.Replaceable,counts[r.Id].Bytes,counts[r.Id].Files)).ToArray();
        bool known=archiveBytes is >0 and <=EccUpdateVerifier.MaxArchive;
        // Reserve both manifest and signature at their download limits. Already
        // staged files are reflected in current free space and never counted twice.
        long download=staged?0:checked((known?archiveBytes!.Value:EccUpdateVerifier.MaxArchive)+EccUpdateDownload.MetadataLimit);
        bool complete=skipped==0;
        long expanded=staged&&expandedBytes is >0 and <=EccUpdateVerifier.MaxExpanded
            ?expandedBytes.Value:EccUpdateVerifier.MaxExpanded;
        long? peak=complete?checked(download+InstallBudget(installed,entries,expanded)):null;
        string message=!complete?"Partial review. Linked, offline or unreadable entries were skipped. Check local access before relying on totals.":
            pending?"Recovery is pending. Preserve the backup and finish recovery before updating.":
            available<download?"Insufficient download space. Review available space on the ECC drive and retry.":
            available<peak?"Free space is below the conservative update estimate. Keep the rollback copy and check space before installing.":
            "The estimated update fits. ECC checks again before installation.";
        return new(complete,message,total-free,free,available,total,logical,files,skipped,pending,
            download,known,staged,peak,complete&&!pending?counts["cache"].Bytes:0,categories);
    }

    internal async Task<object> ReviewAsync(string root,EccUpdates.Snapshot state,string area,
        CancellationToken token,Func<bool>? authorized=null)
    {
        var timer=Stopwatch.StartNew();
        bool entered=false;
        void Trace(string level,string text,double? ms=null){
            try{DesktopTrace.Log(level,area,text,ms);}catch(Exception){/* Logging must never stop a review. */}
        }
        Trace("DEBUG","Checking the local storage review gate and update size hint.");
        Trace("CONTEXT","Counting ECC files to explain space use and protect recovery copies. Nothing will be deleted.");
        try{
            if(authorized?.Invoke()==false)throw new UnauthorizedAccessException();
            if(state.busy)return new{ok=false,message="Wait for the current update check or download to finish, then review storage."};
            entered=gate.Wait(0);
            if(!entered)return new{ok=false,message="A storage review is already running. Retry after it finishes."};
            using var deadline=CancellationTokenSource.CreateLinkedTokenSource(token);
            deadline.CancelAfter(TimeSpan.FromSeconds(20));
            var report=await Task.Run(async ()=>{
                Trace("PERF","Storage worker wait",timer.Elapsed.TotalMilliseconds);
                var local=Scan(root,state.archiveBytes,state.staged,deadline.Token,state.expandedBytes);
                if(ReadLocations==null||local.pending||!local.complete)return local;
                if(authorized?.Invoke()==false)throw new UnauthorizedAccessException();
                Trace("CONTEXT","Checking saved local server folders separately. Game files are outside the ECC recovery estimate.");
                var started=timer.Elapsed.TotalMilliseconds;
                using var gameTime=CancellationTokenSource.CreateLinkedTokenSource(deadline.Token);
                gameTime.CancelAfter(TimeSpan.FromMilliseconds(Math.Clamp(18000-timer.ElapsedMilliseconds,1,15000)));
                try{
                    var locations=await ReadLocations(gameTime.Token).ConfigureAwait(false);
                    if(authorized?.Invoke()==false)throw new UnauthorizedAccessException();
                    var games=MeasureGames(root,locations,gameTime.Token);
                    if(games.skipped>0)Trace("ERROR",$"Could not include {games.skipped} server locations or entries. Game totals are partial. Check saved local folders, launch files, links and permissions in Profiles.");
                    Trace("CONTEXT",$"Counted {games.folders} distinct server folders. No game file belongs to the cleanup preview.");
                    return local with { games=games };
                }catch(OperationCanceledException) when(!deadline.IsCancellationRequested){
                    Trace("ERROR","Game folder review timed out. ECC totals are still available. Retry after disk activity and profile changes finish.");
                    return local with { games=GameReport.Unavailable };
                }catch(Exception ex) when(ex is not (UnauthorizedAccessException or OperationCanceledException)){
                    Trace("ERROR",$"Saved server locations could not be read ({ex.GetType().Name}). ECC totals are still available. Refresh Profiles and retry the review.");
                    return local with { games=GameReport.Unavailable };
                }finally{Trace("PERF","Reading saved profiles and measuring server folders",timer.Elapsed.TotalMilliseconds-started);}
            },deadline.Token).ConfigureAwait(false);
            deadline.Token.ThrowIfCancellationRequested();
            if(authorized?.Invoke()==false)throw new UnauthorizedAccessException();
            if(!report.complete)Trace("ERROR",$"Skipped {report.skipped} entries. "+report.message);
            Trace("CONTEXT",$"Counted {report.files} local files. No cleanup or update was started.");
            return report;
        }catch(OperationCanceledException){
            bool cancelled=token.IsCancellationRequested;
            var text=cancelled?"Storage review cancelled. No files changed.":
                "Storage review timed out while counting files. No files changed. Retry when the drive is less busy.";
            Trace(cancelled?"CONTEXT":"ERROR",text);
            return new{ok=false,message=text};
        }catch(Exception ex){
            var text=ex switch{
                UnauthorizedAccessException=>"Storage access denied. No totals returned. Check Owner access and local permissions before retrying.",
                InvalidDataException=>"Storage review requires a local ECC folder and valid application inventory. Check the portable installation.",
                _=>"ECC could not safely measure its storage. No files changed. Check the fixed drive, folder permissions and links before retrying."
            };
            Trace("ERROR",text+" ("+ex.GetType().Name+")");
            return new{ok=false,message=text};
        }finally{
            if(entered)gate.Release();
            Trace("PERF","Storage review including worker wait",timer.Elapsed.TotalMilliseconds);
        }
    }
}
