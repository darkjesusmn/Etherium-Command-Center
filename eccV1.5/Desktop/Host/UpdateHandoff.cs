using System.Diagnostics;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed record UpdateHandoff(string Version,string Channel,bool Rollback)
{
    internal static string? HealthFolder {get;private set;}
    internal static string Storage(string root)=>Path.Combine(root,"Backups","EccUpdates");
    private static string Stage(string root,string key)=>Path.Combine(root,"Requirements","Updates",key);
    private static string Package(string root,string version)=>Path.Combine(Stage(root,version),$"ECC-{version}-win-x64.zip");
    private static bool Valid(string version)=>Regex.IsMatch(version,@"\A[0-9]+\.[0-9]+\.[0-9]+(-beta\.[0-9]+)?\z") && version.Length<=64;
    private static void Local(string path){
        for(string? p=path;p!=null;p=Path.GetDirectoryName(p)){
            if(new FileInfo(p).LinkTarget!=null || (Directory.Exists(p)||File.Exists(p)) && File.GetAttributes(p).HasFlag(FileAttributes.ReparsePoint))
                throw new IOException("Linked update paths are not supported.");
        }
    }

    internal static FileStream OpenHost(string root){
        var store=Storage(root);
        Local(store);
        Directory.CreateDirectory(store);
        var handoff=Path.Combine(store,"Handoff.lock");
        var host=Path.Combine(store,"Host.lock");
        Local(host); Local(handoff);
        var token=Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN");
        Environment.SetEnvironmentVariable("ECC_UPDATE_TOKEN",null);
        var lease=File.Open(host,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
        try{
            bool locked=false;
            try{using var check=File.Open(handoff,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);}
            catch(IOException ex) when ((ex.HResult&65535)==32){locked=true;}
            if(!locked && token==null && !File.Exists(Path.Combine(store,"Pending.txt")))return lease;
            if(!locked || token==null || !Regex.IsMatch(token,@"\A[a-f0-9]{32}\z"))
                throw new IOException("Update underway or interrupted. Use Tools/Recover-EccUpdate.ps1 after ECC exits.");
            var folder=Stage(root,token);
            Local(folder);
            if(!File.Exists(Path.Combine(store,"Pending.txt")) || File.Exists(Path.Combine(folder,"Rejected.txt")) || !File.Exists(Path.Combine(folder,"Armed.txt")))throw new InvalidDataException();
            using(var pid=new StreamWriter(File.Open(Path.Combine(folder,"HostPid.txt"),FileMode.CreateNew)))
                pid.Write(Environment.ProcessId);
            HealthFolder=folder;
            return lease;
        }catch{lease.Dispose();throw;}
    }

    internal static int Extract(string version,string channel,string token){
        try{
            if(!Valid(version)|| !EccReleaseFeed.Newer(version) || !Regex.IsMatch(token,@"\A[a-f0-9]{32}\z"))return 2;
            var root=Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,"..","..","..",".."));
            var package=Package(root,version);
            var dest=Path.Combine(Stage(root,token),"Files");
            Local(dest);
            if(Directory.Exists(dest)||!File.Exists(Path.Combine(Stage(root,token),"Armed.txt")))return 3;
            using var held=File.OpenRead(package);
            if(EccUpdateDownload.VerifyOffline(package,channel,CancellationToken.None)!=version)return 4;
            using var zip=new ZipArchive(held,ZipArchiveMode.Read);
            Directory.CreateDirectory(dest);
            foreach(var entry in zip.Entries){
                var target=Path.GetFullPath(Path.Combine(dest,entry.FullName));
                if(!target.StartsWith(dest+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))return 5;
                Local(target);
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                entry.ExtractToFile(target,false);
            }
            if(FileVersionInfo.GetVersionInfo(Path.Combine(dest,"Desktop","Host","bin","Portable","Ecc.Desktop.dll")).ProductVersion!=version)return 6;
            return 0;
        }catch(Exception ex){Console.Error.WriteLine("Update extraction rejected ("+ex.GetType().Name+").");return 1;}
    }

    internal void Prepare(string root,string? offline,CancellationToken token){
        if(!Valid(Version)||!File.Exists(Path.Combine(root,"Start ECC Preview.exe"))||
            !File.Exists(Path.Combine(root,"Tools","EccUpdateWorker.ps1"))||
            new[]{"ECC-Git","ECC-Signing",".git"}.Any(n=>Directory.Exists(Path.Combine(root,n)))||
            File.Exists(Path.Combine(root,"Desktop","Host","Ecc.Desktop.csproj")))
            throw new InvalidOperationException("Use a packaged copy of ECC for updates.");
        var drive=new DriveInfo(Path.GetPathRoot(root)!);
        // Recovery takes priority. Moving a folder with a pending transaction
        // could separate its backup from the interrupted installation.
        if(File.Exists(Path.Combine(Storage(root),"Pending.txt")))
            throw new InvalidOperationException("A recovery transaction is pending.");
        if(drive.DriveType!=DriveType.Fixed)
            throw new InvalidOperationException("A fixed drive is required.");
        foreach(var folder in new[]{Storage(root),Path.Combine(root,"Desktop","Web"),Path.Combine(root,"Desktop","Host","bin","Portable"),Path.Combine(root,"Modules")}){
            Local(folder);
            using var test=new FileStream(Path.Combine(folder,Path.GetRandomFileName()),FileMode.CreateNew,FileAccess.Write,FileShare.None,1,FileOptions.DeleteOnClose);
        }
        if(Rollback){
            if(ReadState(root).rollbackVersion!=Version)throw new InvalidDataException();
            return;
        }
        if(!EccReleaseFeed.Newer(Version))throw new InvalidOperationException("Choose a newer version of ECC.");
        var target=Package(root,Version);
        Local(target);
        if(offline!=null && !string.Equals(offline,target,StringComparison.OrdinalIgnoreCase)){
            if(EccUpdateDownload.VerifyOffline(offline,Channel,token)!=Version)throw new InvalidDataException();
            Directory.CreateDirectory(Stage(root,Version));
            foreach(var ext in new[]{".json",".json.sig",".zip"}){
                token.ThrowIfCancellationRequested();
                var path=Path.ChangeExtension(target,ext);
                Local(path);
                var tmp=path+"."+Guid.NewGuid().ToString("N");
                try{File.Copy(Path.ChangeExtension(offline,ext),tmp); File.Move(tmp,path,true);}
                finally{File.Delete(tmp);}
            }
        }
        if(EccUpdateDownload.VerifyOffline(target,Channel,token)!=Version)throw new InvalidDataException();
        using var zip=ZipFile.OpenRead(target);
        long needed=2*zip.Entries.Sum(e=>e.Length)+(128L<<20);
        var dirs=new Stack<DirectoryInfo>();
        dirs.Push(new(root));
        while(dirs.TryPop(out var dir)){
            foreach(var item in dir.EnumerateFileSystemInfos()){
                token.ThrowIfCancellationRequested();
                if(item.Attributes.HasFlag(FileAttributes.ReparsePoint))throw new IOException("Linked application entry.");
                if(item is DirectoryInfo child){
                    var rel=Path.GetRelativePath(root,child.FullName);
                    if(!rel.Equals(@"Backups\EccUpdates",StringComparison.OrdinalIgnoreCase) &&
                       !rel.Equals(@"Requirements\Updates",StringComparison.OrdinalIgnoreCase)){
                        dirs.Push(child);
                        needed=checked(needed+8192);
                    }
                // Reserve both the full backup and its temporary restore before
                // asking REC to stop. The worker rechecks space after shutdown.
                }else if(item is FileInfo file)needed=checked(needed+2*(file.Length+4096));
            }
        }
        if(drive.AvailableFreeSpace<needed)throw new IOException("Insufficient backup space.");
    }

    // The signed desktop DLL carries its matching worker. Older package inventories
    // deliberately exclude Tools, so never overwrite the installed recovery tools.
    private static string StageWorker(string root,string id){
        var folder=Stage(root,"worker-"+id);
        Local(folder);
        if(Directory.Exists(folder))throw new IOException("Updater folder already exists.");
        Directory.CreateDirectory(folder);
        Local(folder);
        foreach(var name in new[]{"EccUpdateWorker.ps1","EccUpdateBackup.ps1","EccUpdateTransaction.ps1","EccUpdateWindow.ps1"}){
            using var resource=typeof(UpdateHandoff).Assembly.GetManifestResourceStream("ECC.Updater."+name)
                ?? throw new IOException("Missing bundled update component.");
            using var output=new FileStream(Path.Combine(folder,name),FileMode.CreateNew,FileAccess.Write,FileShare.None);
            resource.CopyTo(output);
        }
        return Path.Combine(folder,"EccUpdateWorker.ps1");
    }

    internal void Launch(string root){
        var id=Guid.NewGuid().ToString("N");
        var workerPath=StageWorker(root,id);
        var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe")){
            WorkingDirectory=root,UseShellExecute=false,CreateNoWindow=true};
        info.Environment.Remove("PSModulePath");
        // A separate diagnostic ID links the two processes. The handoff token
        // grants access to recovery state and must never be used as a log ID.
        var request=Guid.NewGuid().ToString("N");
        info.Environment["ECC_UPDATE_REQUEST"]=request;
        DesktopTrace.Log("CONTEXT","ECC Updates","Prepared the isolated update worker. Follow transaction "+request+" in the update log.");
        info.Environment.Remove("ECC_PREVIEW_READY");
        foreach(var arg in new[]{"-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",
            workerPath,"-Root",root,"-HostPid",Environment.ProcessId.ToString(),
            "-Action",Rollback?"Rollback":"Apply","-Token",id,"-Version",Version,"-Channel",Channel,
            "-PreviousVersion",EccReleaseFeed.Current})info.ArgumentList.Add(arg);
        using var worker=Process.Start(info)??throw new IOException();
        var clock=Stopwatch.StartNew();
        while(!File.Exists(Path.Combine(Stage(root,id),"Armed.txt"))){
            if(worker.HasExited||clock.Elapsed.TotalSeconds>15)throw new IOException("Updater failed to acquire the handoff lock. Review update history.");
            Thread.Sleep(100);
        }
    }

    internal sealed record Ledger(string rollbackVersion,Transaction[] transactions);
    // The ledger is local input. Only these display fields cross the browser boundary.
    internal sealed record Transaction(string timestamp,string actor,string version,string level,string outcome,string message,long? elapsedMs){
        internal string? Request {get;init;}
    }
    private static Transaction? ReadTransaction(JsonElement row){
        if(row.ValueKind!=JsonValueKind.Object)return null;
        string? Field(string key)=>row.TryGetProperty(key,out var value)&&value.ValueKind==JsonValueKind.String?value.GetString():null;
        string? level=Field("level"),outcome=Field("outcome");
        if(level==null||outcome==null)return null;
        var operation=Field("action") switch {"Recover"=>"Recovery","Rollback"=>"Rollback",_=>"Update"};
        bool Starts(string prefix)=>Field("message")?.StartsWith(prefix,StringComparison.Ordinal)==true;
        var message=(level,outcome) switch {
            ("DEBUG","Started")=>operation+" worker acquired the offline handoff.",
            ("DEBUG","Checking")=>Field("stage") switch {
                "Preparing ECC" or "Checking installation" or "Verifying update" or "Installing update" or
                "Restarting ECC" or "Preparing rollback" or "Preparing backup" or "Verifying backup" or
                "Checking rollback" or "Checking write access" or "Testing backup restore" or
                "Checking restored files" or "Restoring backup"=>Field("stage")+".",
                _=>operation+" worker entered the next stage."
            },
            ("CONTEXT","Started")=>operation+" requested. Waiting for exclusive access.",
            ("CONTEXT","Offline")=>"Desktop closed and portable installation checked.",
            ("CONTEXT","Verified")=>"Package verified by the installed desktop.",
            ("CONTEXT","Rejected")=>"Startup checks failed. Waiting for ECC to exit before restoring files.",
            ("CONTEXT","Committed")=>"Update committed.",
            ("CONTEXT","Restored")=>"Previous files restored.",
            ("DEBUG","Restored")=>"Reopening ECC after the restore.",
            ("CONTEXT","RelaunchFailed")=>"The restore completed. No automatic retry is scheduled.",
            ("ERROR","RelaunchFailed")=>"Previous files restored. ECC could not confirm startup. Check whether ECC is running before opening Start ECC Preview.exe manually.",
            ("CONTEXT","Failed" or "TimedOut")=>operation+" stopped. No automatic retry.",
            ("ERROR","Display")=>"Progress display unavailable. The worker continued independently.",
            ("ERROR","Restored")=>"Update rejected and previous files restored. Verify the previous version opens before retrying.",
            ("ERROR","Committed")=>"Update committed, but startup confirmation failed. Check whether ECC is running before reopening it, then verify the installed version.",
            ("ERROR","TimedOut") when Starts("The rejected launcher")=>"The launcher did not exit. Keep the backup and Pending.txt. Close ECC and its launcher before running Tools/Recover-EccUpdate.ps1.",
            ("ERROR","TimedOut")=>operation+" timed out waiting for exclusive access. Confirm ECC has exited and review recovery status.",
            ("ERROR","Failed") when Starts("Recovery blocked by a file in use.")=>"Recovery is blocked by an open file. Close applications using the ECC folder and run Tools/Recover-EccUpdate.ps1 after ECC exits.",
            ("ERROR","Failed") when Starts("Recovery access denied.")=>"Recovery needs write access. Check permissions and read-only files. Keep the backup and Pending.txt.",
            ("ERROR","Failed") when Starts("Recovery scope is unclear.")=>"Recovery scope is unclear. Keep Pending.txt and compare the recovery record with a known good backup before restoring files.",
            ("ERROR","Failed") when Starts("Snapshot verification failed.") || Starts("Pending.txt has invalid metadata.")=>"Recovery data failed verification. Keep ECC closed and preserve the snapshot and Pending.txt for inspection.",
            ("ERROR","Failed") when Starts("The temporary restore failed")=>"Backup rehearsal failed before installation. Check free space and folder permissions.",
            ("ERROR","Failed") when Starts("Update interrupted.")=>
                "Update interrupted. Keep Pending.txt and the backup. After ECC exits, review Tools/Recover-EccUpdate.ps1.",
            ("ERROR","Failed")=>operation+" failed. Review update history and the installed version before retrying.",
            ("PERF","Committed" or "Restored" or "Failed" or "TimedOut" or "RelaunchFailed")=>operation+" worker elapsed time.",
            _=>null
        };
        if(message==null)return null;
        string timestamp=row.TryGetProperty("timestamp",out var date)&&date.ValueKind==JsonValueKind.String&&
            date.TryGetDateTimeOffset(out var when)?when.UtcDateTime.ToString("O"):"";
        long? elapsed=row.TryGetProperty("elapsedMs",out var ms)&&ms.ValueKind==JsonValueKind.Number&&
            ms.TryGetInt64(out var n)&&n>=0&&n<=TimeSpan.MaxValue.Ticks/TimeSpan.TicksPerMillisecond?n:null;
        string version=Field("version")??"";
        return new(timestamp,Field("actor")=="Worker"?"Worker":"Unknown",Valid(version)?version:"",
            level,outcome,message,elapsed){Request=Field("request")};
    }
    internal static Ledger ReadState(string root){
        var store=Storage(root);
        if(!Directory.Exists(store))return new("",[]);
        Local(store);
        var last=new DirectoryInfo(store).EnumerateDirectories().Where(d=>Regex.IsMatch(d.Name,@"\A[a-f0-9]{32}\z") &&
            !d.Attributes.HasFlag(FileAttributes.ReparsePoint)).Select(d=>new FileInfo(Path.Combine(d.FullName,"Committed.txt")))
            .Where(f=>f.Exists).OrderByDescending(f=>f.LastWriteTimeUtc).FirstOrDefault();
        string version="";
        if(last!=null){
            var prev=new FileInfo(Path.Combine(last.DirectoryName!,"Previous.txt"));
            Local(prev.FullName);
            if(prev.Exists && prev.Length<128)version=File.ReadAllText(prev.FullName).Trim();
        }
        var history=Path.Combine(store,"History.jsonl");
        Local(history);
        var rows=new List<Transaction>();
        if(File.Exists(history)){
            using var file=File.Open(history,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            if(file.Length>65536)file.Seek(-65536,SeekOrigin.End);
            using var reader=new StreamReader(file);
            while(reader.ReadLine() is {} line){
                try{if(ReadTransaction(JsonSerializer.Deserialize<JsonElement>(line)) is {} entry)rows.Add(entry);}
                catch(JsonException){continue;}
            }
        }
        return new(Valid(version)?version:"",rows.TakeLast(20).Reverse().ToArray());
    }
}

internal sealed partial class DesktopWindow
{
    internal UpdateHandoff? PendingUpdate {get;private set;}
    private string offlinePath="",offlineVersion="";
    private UpdateHandoff.Ledger ledger=new("",[]);

    private async Task ConfirmUpdateHealth(string folder,CancellationToken token){
        var timer=Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG","ECC Updates","Checking updated Dashboard, settings and profile inventory before enabling automation.");
        try{
            var settings=RunSettingsWorker(root,"{\"op\":\"Get\"}",token);
            var profiles=RunSettingsWorker(root,"{}",token,true);
            await Task.WhenAll(settings,profiles);
            var list=await profiles;
            var config=await settings;
            if(!config.GetProperty("ok").GetBoolean() || config.GetProperty("result").GetProperty("values").ValueKind!=JsonValueKind.Object ||
                !list.GetProperty("ok").GetBoolean() || list.GetProperty("issues").GetArrayLength()!=0 ||
                list.GetProperty("profiles").GetArrayLength()!=(Directory.Exists(Path.Combine(root,"Profiles"))?
                    Directory.EnumerateFiles(Path.Combine(root,"Profiles"),"*.json").Count():0))
                throw new InvalidDataException("Settings or profile verification failed.");
            File.WriteAllText(Path.Combine(folder,"Ready.tmp"),EccReleaseFeed.Current);
            File.Move(Path.Combine(folder,"Ready.tmp"),Path.Combine(folder,"Healthy.txt"));
            while(!File.Exists(Path.Combine(folder,"Accepted.txt"))){
                if(timer.Elapsed.TotalSeconds>90||File.Exists(Path.Combine(folder,"Rejected.txt")))throw new IOException("Update not committed.");
                await Task.Delay(150,token);
            }
            DesktopTrace.Log("CONTEXT","ECC Updates","Updated desktop opened and user data was confirmed.");
        }catch{
            DesktopTrace.Log("ERROR","ECC Updates","Updated startup could not be confirmed. Leaving recovery to the offline worker.");
            throw;
        }finally{DesktopTrace.Log("PERF","ECC Updates","Updated startup health review",timer.Elapsed.TotalMilliseconds);}
    }

    private async Task LoadUpdateLedger(CancellationToken token){
        try{
            ledger=await Task.Run(()=>UpdateHandoff.ReadState(root),token);
            // History stays intact in Settings. Only replay the newest worker request at startup.
            var rows=ledger.transactions;
            if(rows.Length==0)return;
            var request=rows[0].Request;
            int count=0;
            while(count<rows.Length){
                var row=rows[count];
                if(row.Request!=request)break;
                // Older workers had no request ID. PERF ends an attempt and DEBUG Started opens it.
                if(request==null && count>0 && row.level=="PERF")break;
                count++;
                if(request==null && row.level=="DEBUG" && row.outcome=="Started")break;
            }
            for(int i=count-1;i>=0;i--){
                var row=rows[i];
                string detail="Previous update · "+row.message;
                if(row.level=="ERROR" && row.outcome!="Display")DesktopTrace.MonitorError("ECC Updates",detail);
                else DesktopTrace.Known(row.level,"ECC Updates",detail,row.level=="PERF"?row.elapsedMs:null);
            }
        }catch(OperationCanceledException) when(token.IsCancellationRequested){}
        catch(Exception){DesktopTrace.MonitorError("ECC Updates","Cannot read update history. Check access to Backups/EccUpdates and verify the installed version.");}
    }

    private object UpdateView(EccUpdates updater){
        var data=JsonSerializer.SerializeToElement(updater.Status).EnumerateObject().ToDictionary(p=>p.Name,p=>p.Value);
        data["offlineVersion"]=JsonSerializer.SerializeToElement(offlineVersion);
        data["rollbackAvailable"]=JsonSerializer.SerializeToElement(ledger.rollbackVersion!="");
        data["rollbackVersion"]=JsonSerializer.SerializeToElement(ledger.rollbackVersion);
        data["transactions"]=JsonSerializer.SerializeToElement(ledger.transactions);
        return data;
    }

    private static int browserUpdateId;
    // Called on the UI thread after the reauthenticated Owner's response has completed.
    private async Task<string?> InstallFromBrowserAsync(string version,Func<bool> active,CancellationToken token){
        if(lan is not {} listener || !interfaceReady ||
           screenshot!=null || token.IsCancellationRequested || !active() ||
           updates is not {} updater || !updater.TryReserveHandoff())
            return "Wait for startup and downloads to finish and confirm Owner access.";
        var area=DesktopTrace.Context("ECC Updates · Browser install",Interlocked.Increment(ref browserUpdateId),default);
        var elapsed=Stopwatch.StartNew();
        bool prepared=false;
        try{
            var status=updater.Status;
            if(!status.staged || string.IsNullOrEmpty(version) || version!=status.version ||
               version.Contains('-') && status.channel!="Beta")
                return "Check GitHub and select the verified download again.";
            var handoff=new UpdateHandoff(version,version.Contains('-')?"Beta":"Stable",false);
            DesktopTrace.Log("DEBUG",area,"Checking the staged package before taking browser access offline.");
            await Task.Run(()=>handoff.Prepare(root,null,token),token);
            prepared=true;
            await lanGate.WaitAsync(token);
            try{
                if(token.IsCancellationRequested || lan!=listener || !lanPending.IsEmpty || !active())
                    return "Browser access changed or requests are pending. Review and retry.";
                if(updateReview || exitConfirmed || servers is not {} owner || owner.Exiting)
                    return "Wait for Server Control and finish any shutdown review.";
                if(owner.UpdateBlocker() is {} blocker)return blocker;
                // A refused update must leave the original port and sessions usable.
                // Normal application shutdown disposes the listener after a successful commit.
                string? ValidateCommit(){
                    var current=updater.Status;
                    if(token.IsCancellationRequested || lan!=listener || !active())
                        return "Browser Owner approval expired or was revoked. Sign in and approve the update again.";
                    if(!current.ready || current.busy || !current.staged || current.version!=version || current.channel!=status.channel)
                        return "The verified download or channel changed during shutdown review. Check the version and approve again.";
                    if(!listener.TrySealForUpdate(active))
                        return "Browser activity or Owner access changed. Wait for pending requests to finish and confirm access before retrying.";
                    return null;
                }
                DesktopTrace.Log("CONTEXT",area,$"Browser Owner requested ECC {version}. Keeping browser access open through the safety checks.");
                return await ExitForUpdateAsync(()=>PendingUpdate=handoff,area,lanGateHeld:true,validateCommit:ValidateCommit);
            }finally{lanGate.Release();}
        }catch(OperationCanceledException) when(token.IsCancellationRequested && !prepared){
            return "ECC closed during package review. The installer did not start.";
        }catch(Exception ex){
            return DesktopTrace.Failure(area,prepared?"update.handoff":DesktopTrace.UpdateRefusal(ex,false));
        }finally{
            if(PendingUpdate==null)updater.ReleaseHandoff();
            DesktopTrace.Log("PERF",area,"Browser update review and handoff time",elapsed.Elapsed.TotalMilliseconds);
        }
    }

    private async Task<string?> RequestUpdateAsync(EccUpdates updater,JsonElement input,bool rollback,CancellationToken token,string area){
        if(lan!=null||screenshot!=null||!interfaceReady||!Environment.UserInteractive||!updater.TryReserveHandoff())
            return "Use the local desktop with browser access off and wait for startup and downloads to finish.";
        bool prepared=false;
        try{
            var status=updater.Status;
            bool offline=!rollback && input.GetProperty("source").GetString()=="offline";
            var version=rollback?ledger.rollbackVersion:offline?offlineVersion:status.staged?status.version:"";
            if(version==""||!input.TryGetProperty("version",out var selected)||selected.GetString()!=version)
                return "Selection changed. Review the version and try again.";
            if(!rollback && version.Contains('-') && status.channel!="Beta")return "Choose Beta before installing a beta package.";
            var handoff=new UpdateHandoff(version,version.Contains('-')?"Beta":"Stable",rollback);
            var source=offline?offlinePath:null;
            DesktopTrace.Log("DEBUG",area,rollback?"Checking the selected rollback point.":"Preparing local version and package review.");
            await Task.Run(()=>handoff.Prepare(root,source,token),token);
            prepared=true;
            if(lan!=null||token.IsCancellationRequested)return "Browser access or shutdown interrupted the review.";
            var action=rollback?"Roll back to":"Install";
            if(MessageBox.Show(this,$"{action} ECC {version}? ECC will stop and save any active REC session, verify a backup and restart. Running servers will block this action.",
                "Etherium Command Center",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)
                return "Restart cancelled. No application files changed.";
            string? ValidateCommit(){
                var current=updater.Status;
                if(token.IsCancellationRequested || !current.ready || current.busy || current.channel!=status.channel ||
                   (rollback ? ledger.rollbackVersion!=version : offline ? offlineVersion!=version || offlinePath!=source :
                    !current.staged || current.version!=version))
                    return "The update selection or channel changed during shutdown review. Review the version and approve again.";
                return null;
            }
            return await ExitForUpdateAsync(()=>PendingUpdate=handoff,area,validateCommit:ValidateCommit);
        }catch(OperationCanceledException) when(token.IsCancellationRequested && !prepared){
            return "ECC closed during package review. The installer did not start.";
        }catch(Exception ex){
            return DesktopTrace.Failure(area,prepared?"update.handoff":DesktopTrace.UpdateRefusal(ex,rollback));
        }finally{if(PendingUpdate==null)updater.ReleaseHandoff();}
    }
}
