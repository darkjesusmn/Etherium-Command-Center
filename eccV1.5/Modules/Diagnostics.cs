using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using System.Management.Automation;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    public sealed class RecorderStorageException : IOException {
        internal RecorderStorageException(string message) : base(message) { }
    }
    public sealed class RecorderMaintenance : IDisposable {
        internal FileStream Lease;
        internal bool Released;
        internal bool RestoreAttempted;
        public readonly bool WasRecording;
        public readonly string Directory;
        public readonly string Id;
        public readonly int SampleIntervalMs,FileLimitMB,SegmentLimit;
        public readonly DateTime StartedUtc;
        internal readonly long Started;
        internal RecorderMaintenance(string directory,bool recording,FileStream lease,int sampleMs,int fileMb,int segments){Directory=directory;WasRecording=recording;Lease=lease;Id=Guid.NewGuid().ToString("N");SampleIntervalMs=sampleMs;FileLimitMB=fileMb;SegmentLimit=segments;StartedUtc=DateTime.UtcNow;Started=Stopwatch.GetTimestamp();}
        public void Dispose(){Diagnostics.EndStorageMaintenance(this);}
    }
    // Scalar observation owned by one UI batch. No controls, callbacks, entries or
    // exceptions are retained. Finish-handler outcome and later layout differ.
    public sealed class UiRenderObservation {
        internal readonly long Id, Requested=Stopwatch.GetTimestamp();
        internal readonly DateTime RequestedUtc=DateTime.UtcNow;
        internal readonly string Kind, Parent;
        internal long Admitted, FirstPass, FinishStarted, CallbackStarted;
        internal double CallbackMs, FinishMs, TimerCleanupMs, RenderMs, LayoutMs, PassMs;
        internal int Total, Completed, Passes, Retained;
        internal bool CallbackAttempted, CallbackReturned, FinishBodyReturned, CallbacksRetained;
        internal bool InPass, Finished, LayoutReturned, Blocked, TimerCleanupReturned;
        internal string FinishOutcome="unknown";
        internal UiRenderObservation(long id,string kind,string parent){Id=id;Kind=kind;Parent=parent;}
        public long BatchId {get{return Id;}}
        public string AdmissionParentId {get{return Parent;}}
        public void Admit(int entries){try{Total=Math.Max(0,entries);Admitted=Stopwatch.GetTimestamp();Diagnostics.RenderObservation(this,"admitted","admitted");}catch{}}
        public void Refuse(bool disposed){try{Diagnostics.RenderObservation(this,"refused",disposed?"host_disposed":"application_closing");}catch{}}
        public void BlockPendingLayout(){try{Diagnostics.RenderObservation(this,"blocked","layout_cleanup_pending");}catch{}}
        public void RefusePendingCleanup(){try{Diagnostics.RenderObservation(this,"refused","cleanup_pending");}catch{}}
        public void BlockPendingCleanup(){try{Diagnostics.RenderObservation(this,"blocked","cleanup_pending");}catch{}}
        public void RefusePendingLayout(){try{Diagnostics.RenderObservation(this,"refused","layout_cleanup_pending");}catch{}}
        public void SetupFailed(){try{Diagnostics.RenderObservation(this,"setup_failed","failed");}catch{}}
        public void StartPass(){try{InPass=true;if(FirstPass==0){FirstPass=Stopwatch.GetTimestamp();Diagnostics.RenderObservation(this,"started","started");}}catch{}}
        public void StartFinish(){FinishStarted=Stopwatch.GetTimestamp();}
        public void ObserveTimerCleanup(){TimerCleanupReturned=true;TimerCleanupMs=Elapsed(FinishStarted);}
        public void StartCallback(){CallbackAttempted=true;CallbackStarted=Stopwatch.GetTimestamp();}
        public void EndCallback(bool returned){CallbackReturned=returned;CallbackMs=Elapsed(CallbackStarted);}
        public void ObserveFinish(string outcome,int completed,int retained,bool callbacks,bool bodyReturned){try{
            Finished=true;FinishOutcome=outcome=="Completed"||outcome=="Failed"||outcome=="Cancelled"?outcome:"unknown";
            Completed=Math.Max(0,completed);Retained=Math.Max(0,retained);CallbacksRetained=callbacks;FinishBodyReturned=bodyReturned;FinishMs=Elapsed(FinishStarted);
            Diagnostics.RenderObservation(this,"finish_observed",FinishOutcome);
        }catch{}}
        public void EndPass(double elapsed,double render,double layout,bool failed,bool layoutReturned,int completed){try{
            InPass=false;Passes++;Completed=Math.Max(0,completed);LayoutReturned=layoutReturned;
            if(Valid(elapsed)&&Valid(render)&&Valid(layout)&&render+layout<=elapsed+0.001){PassMs+=elapsed;RenderMs+=render;LayoutMs+=layout;}
            // Repeated layout faults cannot create a timer-rate diagnostic storm.
            // A later successful pass records recovery; it does not prove paint.
            bool report=Finished || (failed&&!Blocked) || (!failed&&Blocked);
            string outcome=failed?"pass_failed":Blocked?"pass_recovered":"pass_returned";Blocked=failed;
            if(report)Diagnostics.RenderObservation(this,"pass_observed",outcome);
        }catch{}}
        internal static bool Valid(double value){return !Double.IsNaN(value)&&!Double.IsInfinity(value)&&value>=0;}
        internal static double Elapsed(long start){return start==0?-1:(Stopwatch.GetTimestamp()-start)*1000.0/Stopwatch.Frequency;}
    }

    public sealed class DiagnosticSpan {
        public string Id, ParentId, Name, Location, Outcome;
        internal long Started;
        internal DiagnosticSpan Previous;
        internal bool ContainsWindow;
        internal double? FirstWindowPaintMs;
        internal string UiActionName;
        internal bool UiActionEnded;
        internal int Ended;
    }

    // One immediate UI append, never a retained control, line or exception. A native
    // call can mutate text before throwing: confirmation and retry safety differ.
    public sealed class LogAppendOutcome {
        static long sequence;
        public readonly long Id=Interlocked.Increment(ref sequence);
        public readonly DateTime StartedUtc=DateTime.UtcNow;
        public string Status="failed", Stage="target", ErrorType, CleanupErrorType;
        public bool AppendAttempted, AppendConfirmed;
        public bool CanRetry { get { return !AppendAttempted; } }
        public double ElapsedMs, CaptureMs, AppendMs, TrimMs, RestoreMs;
        public static string ErrorKind(Exception error) {
            if(error==null)return null;
            error=error.GetBaseException();
            if(error is ObjectDisposedException)return "System.ObjectDisposedException";
            if(error is InvalidOperationException)return "System.InvalidOperationException";
            if(error is ArgumentException)return "System.ArgumentException";
            if(error is System.ComponentModel.Win32Exception)return "System.ComponentModel.Win32Exception";
            if(error is OutOfMemoryException)return "System.OutOfMemoryException";
            return "other";
        }
    }

    // Reused by the delivery owner; fixed stage names never contain log content.
    public sealed class LogDeliveryTrace {
        readonly long[] ticks = new long[7];
        readonly int[] counts = new int[18];
        long changed;
        int stage;
        bool finished;
        internal int FinalStage;
        int failureStage=-1;
        // The queue combines Program and Discord, but their controls can
        // fail independently. Keep only a fixed bit per display surface.
        const int ProgramView=1, DiscordView=2, GameView=4;
        internal int FailedViews,ConfirmedViews;
        internal void Reset() {
            Array.Clear(ticks,0,ticks.Length); Array.Clear(counts,0,counts.Length);
            changed=Stopwatch.GetTimestamp(); stage=0; finished=false; FinalStage=0; failureStage=-1;
            FailedViews=ConfirmedViews=0;
        }
        public void JournalResult(string journal) {
            switch(journal){case "admitted":counts[0]++;break;case "refused":counts[1]++;break;case "unavailable":counts[2]++;break;case "ignored":counts[3]++;break;default:counts[4]++;break;}
        }
        public void ProgramResult(LogAppendOutcome result) { ProgramResult(result,false); }
        public void ProgramResult(LogAppendOutcome result,bool discord) {
            int offset=AppendOffset(result);counts[5+offset]++;
            int view=discord?DiscordView:ProgramView;
            if(offset!=0){FailedViews|=view;FailedAt(4);}
            else ConfirmedViews|=view;
        }
        static int AppendOffset(LogAppendOutcome result) {
            if(result==null)return 2;
            switch(result.Status){case "appended":return 0;case "partial":return 1;case "unknown":return 2;case "failed":return 3;default:return 4;}
        }
        public void GameResult(LogAppendOutcome result) {
            int offset=AppendOffset(result);counts[10+offset]++;
            if(offset!=0)FailedAt(6);else ConfirmedViews|=GameView;
        }
        public void GameBuffered(int evicted) {counts[15]++;counts[16]+=Math.Max(0,evicted);}
        public void GameInvalid() {counts[17]++;}
        internal bool HasConfirmedDisplay { get { return counts[5]+counts[10]>0; } }
        public void FailedAt(int at) {
            if(at==6)FailedViews|=GameView; // Includes pending-line flush failures.
            if(failureStage<0 && at>=0 && at<ticks.Length)failureStage=at;
        }
        public void Change(int next) {
            if(finished || next<0 || next>=ticks.Length)return;
            long now=Stopwatch.GetTimestamp(); if(stage>0)ticks[stage]+=Math.Max(0,now-changed);
            changed=now; stage=next;
        }
        public void Finish() { if(finished)return; FinalStage=stage; Change(0); finished=true; }
        internal void AddFields(Dictionary<string,object> values,double elapsed,bool failed) {
            string[] names={"other","parserUi","shutdown","programJournal","programDisplay","gameIngress","gameDisplay"};
            double total=0;
            for(int i=1;i<ticks.Length;i++){double ms=ticks[i]*1000.0/Stopwatch.Frequency;total+=ms;values[names[i]+"Ms"]=Math.Round(ms,3);}
            values["otherMs"]=Math.Round(Math.Max(0,elapsed-total),3);
            values["failedPhase"]=failed?(object)names[failureStage>=0?failureStage:FinalStage]:null;
            string[] counterNames={"journalAdmitted","journalRefused","journalUnavailable","journalIgnored","journalUnknown",
                "programAppended","programPartial","programUnknown","programFailed","programUnavailable",
                "gameAppended","gamePartial","gameUnknown","gameFailed","gameUnavailable","gameBuffered","gameBufferEvicted","gameInvalid"};
            for(int i=0;i<counts.Length;i++)values[counterNames[i]]=counts[i];
            values["programDisplayNotAttempted"]=Math.Max(0,(int)values["programEntries"]-counts[5]-counts[6]-counts[7]-counts[8]-counts[9]);
            values["gameDisplayNotAttempted"]=Math.Max(0,(int)values["gameEntries"]-counts[10]-counts[11]-counts[12]-counts[13]-counts[14]-counts[15]-counts[17]);
            values["entryCountMeaning"]="program/game entries are dequeued; appended means managed finalization returned; journal admission is not persistence";
        }
    }

    // Independent of PowerShell runspaces and ECC's operational log queues.
    public static class Diagnostics {
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint creation,uint flags,IntPtr template);
        [DllImport("kernel32.dll",SetLastError=true)]
        static extern bool GetFileInformationByHandleEx(SafeFileHandle handle,int kind,[Out] byte[] data,uint length);
        static void CheckPortableFile(SafeFileHandle handle) {
            // FILE_STANDARD_INFO.NumberOfLinks and FILE_ATTRIBUTE_TAG_INFO.FileAttributes.
            var info=new byte[24];
            if(handle.IsInvalid || !GetFileInformationByHandleEx(handle,1,info,24) || BitConverter.ToUInt32(info,16)!=1 ||
               !GetFileInformationByHandleEx(handle,9,info,8) || (BitConverter.ToUInt32(info,0)&0x400)!=0)
                throw new IOException("ECC storage cannot use linked or unverified files.");
        }
        static FileStream OpenRecorderFile(string path,FileMode mode,FileAccess access,FileShare share) {
            var file=new FileStream(path,mode,access,share);
            try {CheckPortableFile(file.SafeFileHandle);return file;}
            catch {file.Dispose();throw;}
        }
        // Startup validated a snapshot. Profiles can be edited while a recorder
        // or worker is still active. Check this operation's inputs before IO.
        static readonly string[] claimFields={"FolderPath","WorkingDirectory","Executable","BackupDir","ConfigRoot","ConfigRoots",
            "ServerLogRoot","ServerLogPath","ServerLogFile","FikaLogPath","SavePath","WorldPath","SaveDirectory","WorldDirectory"};
        static readonly HashSet<string> ownedRoots=new HashSet<string>(new[]{"Config","Profiles","Logs","Backups","Exports",
            "Desktop","Requirements","Modules","Tools","Notices","Packaging","Artwork","Layouts"},StringComparer.OrdinalIgnoreCase);
        // Repeated log batches still read the current bytes. Cache only the
        // projection of path fields, never the entire profile or parsed secrets.
        [ThreadStatic] static Dictionary<string,Dictionary<string,object>> parsedClaims;
        static Dictionary<string,object> ReadClaimFields(string file) {
            using(var input=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete)) {
                CheckPortableFile(input.SafeFileHandle);
                if(input.Length>8*1024*1024)throw new IOException("Oversized profile refused.");
                if(parsedClaims==null)parsedClaims=new Dictionary<string,Dictionary<string,object>>();
                string key;
                using(var hash=System.Security.Cryptography.SHA256.Create())key=Convert.ToBase64String(hash.ComputeHash(input));
                Dictionary<string,object> result;
                if(parsedClaims.TryGetValue(key,out result))return result;
                input.Position=0;
                using(var reader=new StreamReader(input,new System.Text.UTF8Encoding(false,true))) {
                    var json=new JavaScriptSerializer {MaxJsonLength=8*1024*1024};
                    var fields=json.DeserializeObject(reader.ReadToEnd()) as IDictionary<string,object>;
                    if(fields==null)throw new IOException("Cannot verify a saved profile.");
                    result=new Dictionary<string,object>(StringComparer.OrdinalIgnoreCase);
                    foreach(var pair in fields)
                        if(Array.Exists(claimFields,delegate(string field){return field.Equals(pair.Key,StringComparison.OrdinalIgnoreCase);}))
                            result.Add(pair.Key,pair.Value);
                    if(parsedClaims.Count>=64)parsedClaims.Clear();
                    parsedClaims.Add(key,result);
                    return result;
                }
            }
        }
        static void CheckProfileClaims(string app,string output) {
            string folder=Path.Combine(app,"Profiles");
            FileAttributes attributes;
            try {attributes=File.GetAttributes(folder);}
            catch(FileNotFoundException){return;}
            catch(DirectoryNotFoundException){return;}
            if((attributes&(FileAttributes.Directory|FileAttributes.ReparsePoint))!=FileAttributes.Directory)
                throw new IOException("ECC cannot verify profile storage.");
            var checkedPaths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(string file in Directory.EnumerateFiles(folder,"*.json")) {
                if((File.GetAttributes(file)&FileAttributes.ReparsePoint)!=0)throw new IOException("Linked profile refused.");
                var profile=ReadClaimFields(file);
                object entry;
                if(!profile.TryGetValue("FolderPath",out entry)||String.IsNullOrWhiteSpace(entry as string))
                    throw new IOException("Cannot verify a saved game folder.");
                string home=null;
                foreach(string key in claimFields) {
                    if(!profile.TryGetValue(key,out entry)||entry==null)continue;
                    var values=key=="ConfigRoots" && entry is object[] ? (object[])entry : new[]{entry};
                    foreach(object value in values) {
                        if(!(value is string))throw new IOException("Cannot verify a saved game path.");
                        if(String.IsNullOrWhiteSpace((string)value))continue;
                        string path=Environment.ExpandEnvironmentVariables((string)value);
                        if(key=="ServerLogFile"||key=="ServerLogPath")path=Regex.Replace(path,@"[*?](?=[^\\/]*\z)","_");
                        if(home!=null && !Path.IsPathRooted(path))path=Path.Combine(home,path);
                        if(!Regex.IsMatch(path,@"^[A-Za-z]:[\\/]")||Regex.IsMatch(path.Substring(2),@"[:%*?""<>|\x00-\x1f]|~[0-9]"))
                            throw new IOException("Use unambiguous local game paths.");
                        foreach(string part in path.Split('\\','/'))
                            if(part!="." && part!=".." && (part.EndsWith(".")||part.EndsWith(" ")))
                                throw new IOException("Ambiguous game folder refused.");
                        path=Path.GetFullPath(path).TrimEnd('\\');
                        if(key=="Executable"||key=="ServerLogPath"||key=="ServerLogFile"||key=="FikaLogPath")path=Path.GetDirectoryName(path);
                        if(String.IsNullOrEmpty(path)||path.Length<=3)throw new IOException("Use a dedicated game folder.");
                        if(key=="FolderPath")home=path;
                        if(!checkedPaths.Add(path))continue;
                        string prefix=app+"\\", claim=path+"\\";
                        if(prefix.StartsWith(claim,StringComparison.OrdinalIgnoreCase) ||
                           (output+"\\").StartsWith(claim,StringComparison.OrdinalIgnoreCase) ||
                           (claim.StartsWith(prefix,StringComparison.OrdinalIgnoreCase) && ownedRoots.Contains(claim.Substring(prefix.Length).Split('\\')[0])))
                            throw new IOException("Separate game folders from ECC storage before continuing.");
                        string current=path.Substring(0,3);
                        if(new DriveInfo(current).DriveType!=DriveType.Fixed)throw new IOException("Use a fixed local game folder.");
                        foreach(string part in path.Substring(3).Split('\\')) {
                            current=Path.Combine(current,part);
                            try {if((File.GetAttributes(current)&FileAttributes.ReparsePoint)!=0)throw new IOException("Redirected game path refused.");}
                            catch(FileNotFoundException){break;}
                            catch(DirectoryNotFoundException){break;}
                        }
                    }
                }
            }
        }
        // Check both the canonical destination and every existing parent before
        // creating anything. A lexical prefix alone can cross a junction.
        public static void AssertPortableWrite(string root,string path) {
            if(String.IsNullOrWhiteSpace(root)||String.IsNullOrWhiteSpace(path)||
               !Path.IsPathRooted(root)||!Path.IsPathRooted(path))
                throw new IOException("ECC storage requires absolute paths.");
            string app=Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar);
            string output=Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar);
            if(!output.Equals(app,StringComparison.OrdinalIgnoreCase) &&
               !output.StartsWith(app+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))
                throw new IOException("ECC storage must remain inside this installation.");
            if(output.IndexOf(':',Path.GetPathRoot(output).Length)>=0)
                throw new IOException("ECC storage cannot use alternate streams.");
            for(string current=output;!String.IsNullOrEmpty(current);current=Path.GetDirectoryName(current)){
                try {
                    FileAttributes attributes=File.GetAttributes(current);
                    if((attributes&FileAttributes.ReparsePoint)!=0)
                        throw new IOException("ECC storage cannot use redirected files or folders.");
                    if((attributes&FileAttributes.Directory)==0) {
                        // Metadata only, share existing appenders, open the link itself.
                        using(var file=CreateFile(current,0,7,IntPtr.Zero,3,0x00200000,IntPtr.Zero))
                            CheckPortableFile(file);
                    }
                } catch(FileNotFoundException) { }
                  catch(DirectoryNotFoundException) { }
            }
            CheckProfileClaims(app,output);
        }
        [ThreadStatic] static LogDeliveryTrace deliveryTrace;
        [ThreadStatic] static bool logDeliveryBlocked;
        [ThreadStatic] static int logDeliveryBlockedViews;
        [ThreadStatic] static long logDeliveryLastNotice,logDeliveryFailurePasses;
        static readonly object uiWorkGate=new object();
        static readonly Queue<Dictionary<string,object>> recentUiWork=new Queue<Dictionary<string,object>>();
        static int pulseGc0,pulseGc1,pulseGc2;
        static long pulseKernelTime,pulseUserTime,pulseCpuAt,nextUiRetention;
        static bool pulseCpuAvailable;
        sealed class UiRetentionFrame {
            internal readonly long At;
            internal readonly Dictionary<string,object> Values;
            internal UiRetentionFrame(long at,Dictionary<string,object> values){At=at;Values=values;}
        }
        static volatile UiRetentionFrame uiRetention;
        // UI-owner scalars only: no new registry, owner reference or exception
        // graph is retained by snapshot health. Reset when its pulse is released.
        static bool uiSnapshotLimited;
        static long uiSnapshotLastNotice,uiSnapshotLimitedAt,uiSnapshotLimitedPasses,uiSnapshotFailedPasses;
        static DateTime uiSnapshotLimitedAtUtc;
        static string uiSnapshotLastReason="none";
        static string historyRetentionOwner;
        static long historyRetentionLastNotice,historyRetentionRefusalsSeen,historyRetentionRemovalsSeen;
        static string workspaceRetentionOwner;
        static bool workspaceRetentionBlocked;
        static long workspaceRetentionLastNotice,workspaceRetentionFailuresSeen;
        static bool fontReleaseSeen,fontReleaseBlocked;
        static long fontReleaseFailuresSeen,fontReleaseRecoveriesSeen,fontReleaseLastNotice;
        static long lastUiGapNotice;
        // Accessed only by the owning UI thread's message filter and pulse.
        static long uiMessageCount,previousPulseMessageCount,lastNonTimerMessageAt;
        static int lastNonTimerMessage;
        static void RememberUiWork(string name,double elapsed,long ended) {
            if(!enabled || elapsed<10 || GetCurrentThreadId()!=uiThread)return;
            lock(uiWorkGate){
                while(recentUiWork.Count>=32)recentUiWork.Dequeue();
                recentUiWork.Enqueue(new Dictionary<string,object>{{"name",name},{"elapsedMs",Math.Round(elapsed,3)},{"endedQpc",ended}});
            }
        }
        static Dictionary<string,object>[] UiWorkSince(long since) {
            lock(uiWorkGate){
                while(recentUiWork.Count>0 && (long)recentUiWork.Peek()["endedQpc"]<since)recentUiWork.Dequeue();
                return recentUiWork.ToArray();
            }
        }
        // Only synchronous dispatch on this UI thread. WM_SIZE can arrive outside
        // WM_WINDOWPOSCHANGED or inside it. Their inclusive costs may overlap.
        static string NativePhase(int kind) {
            switch(kind) {
                case 0x000F: case 0x0014: case 0x0085: return "paint";
                case 0x0317: case 0x0318: return "print";
                case 0x0047: case 0x0005: return "layout";
                default: return null;
            }
        }
        // One budget shared across all hooked controls, retired with the probe.
        // No timer, deferred display, or extra publication to flush quiet periods.
        sealed class NativeBudget {
            internal int Depth;
            readonly long[] last=new long[3], suppressed=new long[3];
            internal void Observe(Type controlType,int kind,long start,long end,string parent,int depth,bool returned) {
                if(!enabled || end<=start)return;
                string phase=NativePhase(kind);
                double elapsed=Ms(end-start);
                if(phase==null || elapsed<10)return;
                RememberUiWork("native:"+controlType.Name+":"+kind,elapsed,end);
                if(elapsed<100)return;
                int slot=phase=="paint"?0:phase=="print"?1:2;
                if(last[slot]!=0 && end-last[slot]<Stopwatch.Frequency){
                    if(suppressed[slot]<long.MaxValue)suppressed[slot]++;
                    return;
                }
                long skipped=suppressed[slot];
                last[slot]=end;
                suppressed[slot]=0;
                Event("ui_native_slow",new Dictionary<string,object>{
                    {"controlType",controlType.Name},{"message",kind},{"elapsedMs",Math.Round(elapsed,3)},{"parentId",parent},
                    {"phase",phase},{"dispatchDepth",depth},{"dispatchReturned",returned},{"startedQpc",start},
                    {"endedQpc",end},{"suppressedSinceLast",skipped}});
            }
        }
        sealed class PauseProbe : IDisposable {
            readonly NativeBudget budget=new NativeBudget();
            sealed class Hook : NativeWindow, IDisposable {
                readonly Control control;
                readonly NativeBudget budget;
                internal Hook(Control value,NativeBudget owner){budget=owner;control=value;control.HandleCreated+=Created;control.HandleDestroyed+=Destroyed;if(control.IsHandleCreated)AssignHandle(control.Handle);}
                void Created(object sender,EventArgs args){if(Handle!=IntPtr.Zero)ReleaseHandle();AssignHandle(control.Handle);}
                void Destroyed(object sender,EventArgs args){if(Handle!=IntPtr.Zero)ReleaseHandle();}
                protected override void WndProc(ref Message message){
                    int kind=message.Msg;
                    if(!enabled || NativePhase(kind)==null){base.WndProc(ref message);return;}
                    string parent=CurrentId;
                    bool returned=false;
                    int depth=++budget.Depth;
                    long start=Stopwatch.GetTimestamp();
                    try{base.WndProc(ref message);returned=true;}finally{
                        budget.Depth--;
                        try{
                            long end=Stopwatch.GetTimestamp();
                            if(Ms(end-start)>=10)budget.Observe(control.GetType(),kind,start,end,parent,depth,returned);
                        }catch{} // Optional evidence cannot replace an exception or change dispatch.
                    }
                }
                public void Dispose(){control.HandleCreated-=Created;control.HandleDestroyed-=Destroyed;if(Handle!=IntPtr.Zero)ReleaseHandle();}
            }
            readonly Dictionary<Control,Hook> hooks=new Dictionary<Control,Hook>();
            internal int Count { get { return hooks.Count; } }
            internal PauseProbe(Control root){Add(root);}
            void Added(object sender,ControlEventArgs args){Add(args.Control);}
            void Removed(object sender,ControlEventArgs args){Remove(args.Control);}
            void Remove(Control control){
                foreach(Control child in control.Controls)Remove(child);
                Hook hook;if(hooks.TryGetValue(control,out hook)){control.ControlAdded-=Added;control.ControlRemoved-=Removed;control.Disposed-=Disposed;hook.Dispose();hooks.Remove(control);}
            }
            void Disposed(object sender,EventArgs args){Remove((Control)sender);}
            void Add(Control control){
                if(control==null || control.IsDisposed || hooks.ContainsKey(control) || hooks.Count>=1024)return;
                hooks.Add(control,new Hook(control,budget));control.ControlAdded+=Added;control.ControlRemoved+=Removed;control.Disposed+=Disposed;
                foreach(Control child in control.Controls)Add(child);
            }
            public void Dispose(){foreach(var pair in hooks){pair.Key.ControlAdded-=Added;pair.Key.ControlRemoved-=Removed;pair.Key.Disposed-=Disposed;pair.Value.Dispose();}hooks.Clear();}
        }
        static PauseProbe pauseProbe;
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
        [DllImport("kernel32.dll")] static extern IntPtr GetCurrentThread();
        [DllImport("kernel32.dll",SetLastError=true)] static extern bool GetThreadTimes(IntPtr thread,out long created,out long exited,out long kernel,out long user);
        [DllImport("user32.dll",SetLastError=true)] static extern uint GetGuiResources(IntPtr process,uint flags);
        [DllImport("kernel32.dll")] static extern bool GetSystemTimes(out long idle, out long kernel, out long user);
        [ThreadStatic] static DiagnosticSpan current;
        static readonly ConcurrentQueue<Dictionary<string, object>> queue = new ConcurrentQueue<Dictionary<string, object>>();
        static readonly AutoResetEvent wake = new AutoResetEvent(false);
        static readonly object lifecycle = new object();
        static readonly object queueGate = new object();
        static Thread recorder;
        static FileStream storageLease;
        static volatile RecorderMaintenance storageMaintenance;
        static volatile bool enabled, stopping;
        static long sequence, dropped, heartbeat, maxGap;
        static long queueFullDrops, oversizedDrops, budgetDrops;
        static string stopMarker = "not_requested";
        static long retainedBytes;
        static long sessionClock;
        sealed class SampleProgress {
            internal long Count;
            internal string First, Last;
        }
        static volatile SampleProgress sampleProgress;
        static int activeWorkers;
        static volatile bool uiReady;
        static uint uiThread, recorderThread;
        static int interval = 2000, maxBytes = 33554432, maxSegments = 4;
        static System.Windows.Forms.Timer pulse;
        static Form attachedForm;
        static EventHandler shownHandler;
        static FormClosedEventHandler closedHandler;
        static bool exitHookInstalled;
        static IDictionary shared;
        static string basePath, sessionId, failure;
        static volatile string activeUiSpan;
        // Only authored captions: never publish editor values, device codes or arbitrary button text.
        static readonly HashSet<string> loggedButtons = new HashSet<string>(StringComparer.Ordinal) {
            "+ Add Game", "Add Mod...", "Browse Configs", "Browse...", "Build / Repair Images", "Build /addvehicle",
            "Cancel", "Cancel Download Login", "Cancel Server Login", "Check Conflicts", "Check Downloader Update",
            "Check Saved Download Login", "Check Server Update", "Check Updates", "Clear", "Close", "Commands", "Config",
            "Copy", "Delete Mod", "Downloader Version", "Full Restart", "Game Images...", "Get More Mods",
            "Insert Into Command Box", "Link Mod CF", "Manager", "Mod Folder", "Next", "Open Folder", "Open Login Page",
            "Open Mod Page", "Open Selected", "Previous", "Refresh", "Reload Bot", "Reload Cmds", "Reload UI", "Remove",
            "Renew Download Login", "Restart", "Restart Server", "Save Changes", "Save File", "Save Notes", "Save Settings",
            "Send", "Server Auth Status", "Server Device Login", "Settings", "Show Server Login Prompt", "Start", "Start All", "Save REC export", "Save REC summary", "Save sanitized summary", "Archive private REC", "Preview ECC log cleanup", "Clear previewed ECC logs",
            "Stop", "Stop All", "Stop Server", "Test API", "Test PID", "Test RCON", "Test REST", "Test STDIN", "Test Telnet",
            "Toggle Mod", "Update Downloader", "Update Mod", "Update Server", "Verify Required Files", "Search", "Link Selected", "Refresh Mods", "Insert Command", "Scan Details", "Spawners"
        };
        static void ActionLog(string message, bool failed,bool debugOnly=false) {
            try {
                var state=shared;
                var output=state==null?null:state["LogQueue"] as ConcurrentQueue<string>;
                if(output!=null)output.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"]["+(failed?"ERROR":debugOnly?"DEBUG":"INFO")+"][Actions] "+message);
            } catch { } // Logging cannot change an action's behavior or exception contract.
        }
        static bool DebugLoggingEnabled {
            get {
                try {
                    var settings=shared==null?null:shared["Settings"] as IDictionary;
                    if(settings==null)return false;
                    object value=settings.Contains("DebugMode")?settings["DebugMode"]:settings["EnableDebugLogging"];
                    return value is bool && (bool)value;
                } catch { return false; }
            }
        }
        static bool filterInstalled;
        // REC starts before the GUI binds the Program Log queue. Hold a bounded
        // startup history and serialize publication with the first bind.
        static readonly Queue<string> pendingRecorderNotices = new Queue<string>();
        static void PublishRecorderNotices() {
            var state=shared;
            var output=state==null?null:state["LogQueue"] as ConcurrentQueue<string>;
            while(output!=null && pendingRecorderNotices.Count!=0){
                output.Enqueue(pendingRecorderNotices.Peek());
                pendingRecorderNotices.Dequeue();
            }
        }
        static void RecorderNotice(string message, bool failed) {
            // Independent of the REC queue: exhaustion/failure disables that queue.
            try {
                lock(pendingRecorderNotices){
                    if(pendingRecorderNotices.Count>=4)pendingRecorderNotices.Dequeue();
                    pendingRecorderNotices.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"]["+(failed?"ERROR":"WARN")+"][Recorder] "+message);
                    PublishRecorderNotices();
                }
            } catch { } // Recorder reporting must not prevent native resource release.
        }
        sealed class SeenWindow { public bool Painted; }
        static readonly ConditionalWeakTable<Form, SeenWindow> windows = new ConditionalWeakTable<Form, SeenWindow>();
        sealed class WindowObserver : IMessageFilter {
            public bool PreFilterMessage(ref Message message) {
                try {
                    if(enabled){
                        uiMessageCount++;
                        if(message.Msg!=0x0113){lastNonTimerMessage=message.Msg;lastNonTimerMessageAt=Stopwatch.GetTimestamp();}
                    }
                    if (enabled && message.Msg == 0x000F) {
                        var control = Control.FromHandle(message.HWnd);
                        var form = control == null ? null : control.FindForm();
                        if (form != null && form.Visible) {
                            var seen = windows.GetValue(form, delegate(Form f) { return new SeenWindow(); });
                            if (!seen.Painted) {
                                seen.Painted = true;
                                for (var span = current; span != null; span = span.Previous) {
                                    span.ContainsWindow = true;
                                    if (!span.FirstWindowPaintMs.HasValue) span.FirstWindowPaintMs = Math.Round(Ms(Stopwatch.GetTimestamp() - span.Started), 3);
                                }
                                Event("window_first_paint", new Dictionary<string, object>{{"windowType", form.GetType().Name}, {"windowTitle", form.Text}, {"parentId", CurrentId}});
                            }
                        }
                    }
                } catch { }
                return false;
            }
        }
        public static bool Enabled { get { return enabled; } }
        public static string LogPath { get { return basePath == null ? null : basePath + "-001.jsonl"; } }
        public static string Failure { get { return failure; } }
        public static void CaptureFailed(string errorType) { failure = "ECC diagnostic recording could not start: " + errorType; enabled = false; }
        public static void CaptureStartFailure(Exception error) {
            if(error is RecorderStorageException)failure="REC replacement refused: "+error.Message;
            else if(error is IOException && (error.HResult & 65535)==32)failure="REC replacement blocked: another recorder or a locked capture owns the storage. No new session started.";
            else if(error is UnauthorizedAccessException)failure="REC replacement blocked: storage access denied. No new session started.";
            else if(error is IOException)failure="REC storage preparation failed. No new session started. Check storage access and preserve existing captures. IO code "+(error.HResult & 65535)+".";
            else failure="ECC diagnostic recording could not start: "+error.GetType().Name;
        }
        public static string CurrentId { get { return current == null ? null : current.Id; } }
        static double Ms(long ticks) { return ticks * 1000.0 / Stopwatch.Frequency; }

        static void RefuseExistingRecorderFiles(string directory) {
            // Strict starts and maintenance restoration require empty storage.
            if(Directory.GetFiles(directory,"ecc-diagnostics-*.jsonl").Length!=0)throw new RecorderStorageException("Existing REC capture files were preserved. Save an export and explicitly archive the prior recording outside managed REC storage before starting a new session.");
        }
        public static string Start(string directory, int sampleMs, int fileMb, int segments) {
            return StartWithBudget(directory,sampleMs,fileMb,segments,false);
        }
        public static int SegmentLimit(int segments,bool multiDay) {
            // Legacy oversized settings must not silently expand their disk budget.
            return Math.Max(1,Math.Min(multiDay ? 32 : 16,segments));
        }
        public static string StartWithBudget(string directory,int sampleMs,int fileMb,int segments,bool multiDay) {
            return StartCore(directory,sampleMs,fileMb,SegmentLimit(segments,multiDay),true);
        }
        public static string StartWithArchive(string directory,int sampleMs,int fileMb,int segments,bool multiDay) {
            return StartCore(directory,sampleMs,fileMb,SegmentLimit(segments,multiDay),false);
        }
        // Called only under the recorder storage lease. Rename within the same
        // directory tree so even a full 4 GiB session needs no second copy.
        static int ArchivePriorCaptures(string directory) {
            var paths=Directory.GetFiles(directory,"ecc-diagnostics-*.jsonl",SearchOption.TopDirectoryOnly);
            if(paths.Length==0)return 0;
            var held=new List<FileStream>();
            string archive=Path.Combine(directory,"Archive",DateTime.UtcNow.ToString("yyyyMMdd-HHmmss")+"Z-"+Guid.NewGuid().ToString("N"));
            int moved=0;
            try {
                foreach(string path in paths) {
                    if(!captureName.IsMatch(Path.GetFileName(path)) || (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)
                        throw new RecorderStorageException("Unrecognized or linked REC file. Check Logs/Diagnostics before retrying.");
                    // Preserve even truncated crash evidence without parsing it.
                    held.Add(OpenRecorderFile(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete));
                }
                CheckCaptureDirectory(archive);
                Directory.CreateDirectory(archive);
                CheckCaptureDirectory(archive);
                foreach(string path in paths) {
                    File.Move(path,Path.Combine(archive,Path.GetFileName(path)));
                    moved++;
                }
                return moved;
            } catch {
                bool split=false;
                for(int i=moved-1;i>=0;i--) {
                    try {File.Move(Path.Combine(archive,Path.GetFileName(paths[i])),paths[i]);}
                    catch {split=true;}
                }
                if(split)throw new RecorderStorageException("Archive interrupted. Prior files are split between Logs/Diagnostics and its Archive folder. Check both before retrying.");
                throw;
            } finally {foreach(var stream in held)stream.Dispose();}
        }
        static string StartCore(string directory,int sampleMs,int fileMb,int segments,bool requireEmpty) {
            lock (lifecycle) {
                ConnectClassicOperations();
                if(storageMaintenance!=null)throw new InvalidOperationException("REC storage maintenance is still owned.");
                if (enabled) return LogPath;
                if (recorder != null && recorder.IsAlive) throw new InvalidOperationException("Previous REC session is still draining.");
                CheckCaptureDirectory(directory);
                interval = Math.Max(1000, sampleMs);
                logDeliveryBlocked=false;logDeliveryBlockedViews=0;logDeliveryLastNotice=0;logDeliveryFailurePasses=0;
                maxBytes = Math.Max(1, Math.Min(128, fileMb)) * 1048576;
                // Maintenance resumes with the already bounded session limits.
                maxSegments = SegmentLimit(segments,true);
                Directory.CreateDirectory(directory);
                FileStream candidate = null, lease = null;
                int replacedFiles=0,archivedFiles=0;long replacedBytes=0;
                try {
                    string leasePath=Path.Combine(directory,"ecc-rec-storage.lock");
                    if(File.Exists(leasePath) && (File.GetAttributes(leasePath)&FileAttributes.ReparsePoint)!=0)throw new RecorderStorageException("REC storage lock is linked.");
                    lease = OpenRecorderFile(leasePath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
                    CheckCaptureDirectory(directory);
                    // Restoration cannot replace a capture another owner wrote
                    // after the preliminary check. Recheck under the same
                    // cross-process lease that protects staging and publication.
                    if(requireEmpty)RefuseExistingRecorderFiles(directory);
                    // One fixed, empty staging file; never accumulates per-session leftovers.
                    string pending = Path.Combine(directory, "ecc-rec-start.pending");
                    if (File.Exists(pending) && ((File.GetAttributes(pending) & FileAttributes.ReparsePoint) != 0 || new FileInfo(pending).Length != 0)) throw new RecorderStorageException("Unexpected REC staging file; previous captures preserved.");
                    candidate = OpenRecorderFile(pending, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read | FileShare.Delete);
                    candidate.WriteByte(0);candidate.Flush(true);candidate.SetLength(0);candidate.Flush(true);
                    // Recheck after staging and under the same storage lease.
                    if(!requireEmpty)archivedFiles=ArchivePriorCaptures(directory);
                    // A late arrival must not be mixed into the new capture.
                    RefuseExistingRecorderFiles(directory);
                    sessionId = DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Process.GetCurrentProcess().Id + "-" + Guid.NewGuid().ToString("N").Substring(0, 6);
                    basePath = Path.Combine(directory, "ecc-diagnostics-" + sessionId);
                    File.Move(pending, LogPath);
                    storageLease = lease; lease = null;
                } catch { if(candidate!=null)candidate.Dispose();if(lease!=null)lease.Dispose();throw; }
                lock(queueGate){
                Dictionary<string, object> stale;
                while(queue.TryDequeue(out stale)) { }
                Interlocked.Exchange(ref dropped, 0);
                queueFullDrops=oversizedDrops=budgetDrops=0;
                stopMarker="not_requested";
                Interlocked.Exchange(ref retainedBytes, 0);
                sessionClock=Stopwatch.GetTimestamp();
                sampleProgress=null;
                failure = null; stopping = false;
                var ownedStream = candidate;
                recorder = new Thread(delegate() { RecordLoop(ownedStream); }); recorder.IsBackground = true; recorder.Name = "ECC diagnostic recorder";
                queue.Enqueue(new Dictionary<string, object> {
                    {"event","session_start"},{"atUtc",DateTime.UtcNow.ToString("o")},{"session",sessionId},{"threadId",GetCurrentThreadId()},
                    {"pid", Process.GetCurrentProcess().Id}, {"logicalProcessors", Environment.ProcessorCount},
                    {"sampleIntervalMs", interval}, {"runtime", Environment.Version.ToString()},{"archivedFiles",archivedFiles},
                    {"timeZone", TimeZoneInfo.Local.Id}, {"maxFileMB", maxBytes/1048576}, {"maxSegments", maxSegments},
                    {"resultPolicy", "handler_returned is not functional success; no command text or editor values recorded"}
                });
                enabled=true;
                }
                try { recorder.Start(); } catch { enabled=false;candidate.Dispose();storageLease.Dispose();storageLease=null;throw; }
                Event("retention_policy",new Dictionary<string,object>{{"policy","preserve-prior-capture-refuse-start"},{"replacedFiles",replacedFiles},{"replacedBytes",replacedBytes},{"budgetBytes",(long)maxBytes*maxSegments}});
                ActionLog("REC started in Logs/Diagnostics. Session budget: "+((long)maxBytes*maxSegments/1048576)+" MiB. Duration depends on event volume. Prior captures were not replaced.",false);
                if(!exitHookInstalled){AppDomain.CurrentDomain.ProcessExit += delegate { Stop(); };exitHookInstalled=true;}
                return LogPath;
            }
        }

        // Called by an owned background operation, never by a UI click handler.
        // Stop drains the recorder first; a failed exclusive lease refuses cleanup.
        public static RecorderMaintenance BeginStorageMaintenance(string directory) {
            string source=Path.GetFullPath(directory);CheckCaptureDirectory(source);
            RecorderMaintenance owner;
            lock(lifecycle){
                if(storageMaintenance!=null)throw new InvalidOperationException("REC storage maintenance already has an owner.");
                bool active=enabled;
                if(recorder!=null && recorder.IsAlive && (basePath==null || !String.Equals(Path.GetDirectoryName(basePath),source,StringComparison.OrdinalIgnoreCase)))throw new InvalidOperationException("REC belongs to different storage; maintenance refused.");
                // Snapshot the actual recording, including explicit native/API
                // starts; human Debug and later preference files are unrelated.
                owner=new RecorderMaintenance(source,active,null,interval,maxBytes/1048576,maxSegments);storageMaintenance=owner;
            }
            // Reserve ownership before draining, but do not hold the lifecycle
            // gate during Join or disk access: UI shutdown queries stay nonblocking.
            try{
                Stop();
                CheckCaptureDirectory(source);
                Directory.CreateDirectory(source);CheckCaptureDirectory(source);
                {
                    string path=Path.Combine(source,"ecc-rec-storage.lock");
                    if(File.Exists(path) && (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new RecorderStorageException("REC storage lock is linked.");
                    owner.Lease=OpenRecorderFile(path,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
                }
                return owner;
            }catch{EndStorageMaintenance(owner);throw;}
        }
        public static bool HasStorageMaintenanceOwner { get { return storageMaintenance!=null; } }
        // An owned cleanup worker may restore only its formerly active recorder,
        // after releasing storage and removing all selected captures. One attempt
        // prevents stale completion from replacing a newer/stopped session. The
        // lifecycle gate excludes local starts; StartCore rechecks emptiness
        // under the cross-process storage lease before any staging/deletion.
        // No disk work moves onto the UI thread.
        public static string RestoreStorageRecording(RecorderMaintenance owner) {
            lock(lifecycle){
                if(owner==null || !owner.Released || !owner.WasRecording || owner.RestoreAttempted)throw new InvalidOperationException("REC restoration does not own an unused released recording snapshot.");
                if(storageMaintenance!=null || enabled || (recorder!=null && recorder.IsAlive))throw new InvalidOperationException("REC restoration is blocked by a newer owner or recording.");
                CheckCaptureDirectory(owner.Directory);
                if(System.IO.Directory.Exists(owner.Directory) && System.IO.Directory.GetFiles(owner.Directory,"ecc-diagnostics-*.jsonl").Length!=0)throw new RecorderStorageException("Preserved captures remain; REC restoration refused.");
                owner.RestoreAttempted=true;long at=Stopwatch.GetTimestamp();DateTime started=DateTime.UtcNow;
                string path=StartCore(owner.Directory,owner.SampleIntervalMs,owner.FileLimitMB,owner.SegmentLimit,true);
                try{Event("recorder_storage_restore",new Dictionary<string,object>{{"ownerId",owner.Id},{"outcome","started"},{"startedAtUtc",started.ToString("o")},{"endedAtUtc",DateTime.UtcNow.ToString("o")},{"startExecutionMs",Math.Round((Stopwatch.GetTimestamp()-at)*1000.0/Stopwatch.Frequency,3)},{"maintenanceStartedAtUtc",owner.StartedUtc.ToString("o")},{"maintenanceElapsedMs",Math.Round((Stopwatch.GetTimestamp()-owner.Started)*1000.0/Stopwatch.Frequency,3)},{"sampleIntervalMs",owner.SampleIntervalMs},{"fileLimitMB",owner.FileLimitMB},{"segmentLimit",owner.SegmentLimit},{"parentId",CurrentId}});}catch{}
                return path;
            }
        }
        public static bool OwnsStorageMaintenance(RecorderMaintenance owner){return owner!=null && Object.ReferenceEquals(storageMaintenance,owner) && !owner.Released;}
        internal static void EndStorageMaintenance(RecorderMaintenance owner) {
            lock(lifecycle){
                if(owner.Released)return;
                if(!Object.ReferenceEquals(storageMaintenance,owner))throw new InvalidOperationException("REC maintenance owner changed; release refused.");
                if(owner.Lease!=null){owner.Lease.Dispose();owner.Lease=null;}
                owner.Released=true;storageMaintenance=null;
            }
        }

        static void CheckCaptureDirectory(string directory) {
            var current = new DirectoryInfo(Path.GetFullPath(directory));
            var storage=current;
            while(current!=null){if(current.Exists && (current.Attributes & FileAttributes.ReparsePoint)!=0)throw new RecorderStorageException("REC storage cannot use linked directories.");current=current.Parent;}
            if(storage.Name.Equals("Diagnostics",StringComparison.OrdinalIgnoreCase) && storage.Parent!=null &&
               storage.Parent.Name.Equals("Logs",StringComparison.OrdinalIgnoreCase) && storage.Parent.Parent!=null)
                CheckProfileClaims(storage.Parent.Parent.FullName,storage.FullName);
        }
        static readonly Regex captureName = new Regex(@"^ecc-diagnostics-(\d{8}-\d{6}-[1-9]\d*-[0-9a-f]{6})-(\d{3})\.jsonl$", RegexOptions.CultureInvariant);
        // Exclusive against writers, with delete sharing for our own bounded cleanup.
        // No recursive deletion, wildcard deletion or caller-provided manifest paths.
        static List<FileStream> OpenVerifiedCaptures(string directory) {
            var files = new List<FileStream>();
            try {
                var groups = new Dictionary<string,List<string>>(StringComparer.Ordinal);
                foreach(string path in Directory.GetFiles(directory,"ecc-diagnostics-*.jsonl",SearchOption.TopDirectoryOnly)) {
                    var match=captureName.Match(Path.GetFileName(path));
                    if(!match.Success)continue;
                    if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new RecorderStorageException("REC capture is linked; cleanup refused.");
                    string id=match.Groups[1].Value;
                    if(!groups.ContainsKey(id))groups[id]=new List<string>();
                    groups[id].Add(path);
                }
                foreach(var group in groups) {
                    string first=Path.Combine(directory,"ecc-diagnostics-"+group.Key+"-001.jsonl");
                    if(!group.Value.Contains(first))throw new RecorderStorageException("REC capture has no verifiable first segment.");
                    // Export/inspection opens every verified segment before use.
                    // Start no longer uses these handles for capture replacement.
                    foreach(string path in group.Value) files.Add(OpenRecorderFile(path,FileMode.Open,FileAccess.Read,FileShare.Delete));
                    FileStream head=files.Find(delegate(FileStream f){return String.Equals(f.Name,Path.GetFullPath(first),StringComparison.OrdinalIgnoreCase);});
                    var bytes=new List<byte>();int b;
                    while(bytes.Count<65536 && (b=head.ReadByte())>=0 && b!=10)bytes.Add((byte)b);
                    if(bytes.Count>=65536)throw new RecorderStorageException("REC capture header is too large.");
                    Dictionary<string,object> header;
                    try{header=new JavaScriptSerializer().Deserialize<Dictionary<string,object>>(System.Text.Encoding.UTF8.GetString(bytes.ToArray()).TrimStart('\ufeff'));}
                    catch{throw new RecorderStorageException("REC capture ownership header is invalid.");}
                    if(header==null || !header.ContainsKey("event") || !Object.Equals(header["event"],"session_start") || !header.ContainsKey("session") || !Object.Equals(header["session"],group.Key))throw new RecorderStorageException("REC capture ownership header is invalid.");
                    head.Position=0;
                }
                return files;
            }catch{foreach(var file in files)file.Dispose();throw;}
        }

        public static string ExportCapture(string directory, string destination) {
            return ExportCapture(directory,destination,null);
        }
        // This is a separate, intentionally lossy projection. No captured key,
        // value, session identifier, exception, timestamp or filename is serialized.
        sealed class ShareSummary {
            const int MaxRowBytes=1048576;
            readonly byte[] row=new byte[MaxRowBytes];
            readonly System.Text.UTF8Encoding utf8=new System.Text.UTF8Encoding(false,true);
            readonly JavaScriptSerializer json=new JavaScriptSerializer {MaxJsonLength=MaxRowBytes,RecursionLimit=32};
            readonly Dictionary<string,long> counts=new Dictionary<string,long>(StringComparer.Ordinal) {
                {"session_start",0},{"session_end",0},{"session_terminal",0},{"sample",0},{"ui_gap",0},{"ui_stall_detected",0},
                {"span_start",0},{"span_end",0},{"exception",0},{"log_signal",0},{"marker",0},{"capture_limit",0}
            };
            long rows,unknown,invalid,oversize,mismatched,drops,missingDrops,gaps;
            int length;
            bool overflow,ended;
            string session;
            int nextSegment;
            public void BeginFile(string name) {
                var match=captureName.Match(Path.GetFileName(name));
                string id=match.Groups[1].Value;
                if(session!=id) {
                    if(session!=null && !ended){gaps++;missingDrops++;}
                    session=id;ended=false;nextSegment=1;
                }
                int number=Int32.Parse(match.Groups[2].Value,System.Globalization.CultureInfo.InvariantCulture);
                if(number!=nextSegment)gaps++;
                nextSegment=number+1;
            }
            public void Consume(byte[] bytes,int size) {
                for(int i=0;i<size;i++){
                    if(bytes[i]==10){FinishRow();continue;}
                    if(length<row.Length)row[length++]=bytes[i];else overflow=true;
                }
            }
            public void EndFile(){if(length!=0 || overflow)FinishRow();}
            void FinishRow(){
                rows++;
                try{
                    if(ended){gaps++;ended=false;}
                    if(overflow){oversize++;return;}
                    Dictionary<string,object> data;
                    try{data=json.Deserialize<Dictionary<string,object>>(utf8.GetString(row,0,length).TrimStart('\ufeff'));}
                    catch(ArgumentException){invalid++;return;}
                    catch(InvalidOperationException){invalid++;return;}
                    catch(FormatException){invalid++;return;}
                    catch(OverflowException){invalid++;return;}
                    object raw;
                    if(data==null || !data.TryGetValue("event",out raw) || !(raw is string)){invalid++;return;}
                    string kind=(string)raw;
                    // capture_limit is emitted outside the regular session envelope.
                    if(kind!="capture_limit" && (!data.TryGetValue("session",out raw) || !Object.Equals(session,raw))){mismatched++;return;}
                    if(!counts.ContainsKey(kind)){unknown++;return;}
                    if(kind=="session_terminal"){
                        ended=true;
                        if(!data.TryGetValue("droppedDiagnosticEvents",out raw) || (!(raw is int) && !(raw is long)) || Convert.ToInt64(raw)<0)missingDrops++;
                        else if(Convert.ToInt64(raw)>0)drops++;
                    }
                    counts[kind]++;
                }finally{length=0;overflow=false;}
            }
            public string Report(int segments,int skipped){
                if(!ended){gaps++;missingDrops++;}
                bool partial=unknown+invalid+oversize+mismatched+drops+missingDrops+gaps+skipped+counts["capture_limit"]>0;
                return json.Serialize(new {
                    format="ECC sanitized REC summary v1",scope="Verified stopped REC segments only",
                    coverage=partial?"partial":"selected categories only",captureCompleteness="unknown",terminalScope="Observed terminal rows only. Validate original segments with ReadDiagnostics.",
                    segments=segments,rows=rows,counts=counts,unknownEvents=unknown,invalidRows=invalid,
                    oversizedRows=oversize,wrongOrMissingSession=mismatched,segmentOrTerminalIssues=gaps,
                    sessionsReportingDrops=drops,unknownTerminalDrops=missingDrops,otherFilesExcluded=skipped,
                    omitted="All original values and names, commands, prompts, paths, configuration, logs, transcripts, screenshots, attachments and other reports. No credential or expiry assessment."
                });
            }
        }
        public static string ExportSanitizedCapture(string directory,string destination,Action<long,long> progress) {
            return ExportCaptureCore(directory,destination,progress,true);
        }
        public static string ExportCapture(string directory, string destination, Action<long,long> progress) {
            return ExportCaptureCore(directory,destination,progress,false);
        }
        static string ExportCaptureCore(string directory,string destination,Action<long,long> progress,bool sanitized) {
            lock(lifecycle) {
                if(enabled || (recorder!=null && recorder.IsAlive))throw new InvalidOperationException("Stop REC and let its recorder finish before exporting.");
                string source=Path.GetFullPath(directory).TrimEnd(Path.DirectorySeparatorChar);
                if(String.IsNullOrWhiteSpace(destination))throw new IOException("An export destination is required.");
                var storage=new DirectoryInfo(source);
                if(!storage.Name.Equals("Diagnostics",StringComparison.OrdinalIgnoreCase)||storage.Parent==null||
                   !storage.Parent.Name.Equals("Logs",StringComparison.OrdinalIgnoreCase)||storage.Parent.Parent==null)
                    throw new IOException("Export requires the portable ECC Logs folder.");
                string app=storage.Parent.Parent.FullName;
                AssertPortableWrite(app,source);
                AssertPortableWrite(app,destination);
                string target=new DirectoryInfo(destination).FullName.TrimEnd(Path.DirectorySeparatorChar);
                if(!target.Equals(app,StringComparison.OrdinalIgnoreCase)&&
                   !target.Equals(Path.Combine(app,"Exports"),StringComparison.OrdinalIgnoreCase)&&
                   !target.Equals(Path.Combine(app,"Exports","REC"),StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Select the portable ECC folder, Exports, or Exports/REC.");
                // Never mix a later private archive into a shareable folder,
                // even when the operator chooses one of its subdirectories.
                for(var parent=new DirectoryInfo(target);parent!=null;parent=parent.Parent){
                    if(parent.Name.StartsWith("ECC-REC-summary-",StringComparison.OrdinalIgnoreCase) ||
                       parent.Name.StartsWith("ECC-REC-export-",StringComparison.OrdinalIgnoreCase) ||
                       File.Exists(Path.Combine(parent.FullName,"ECC-REC-summary.json")) ||
                       File.Exists(Path.Combine(parent.FullName,"ECC-REC-export.txt")))
                        throw new IOException("Choose a destination outside previous REC exports.");
                }
                if(target.Equals(source,StringComparison.OrdinalIgnoreCase) || target.StartsWith(source+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))throw new IOException("Export must be outside managed REC storage.");
                CheckCaptureDirectory(source);CheckCaptureDirectory(target);
                string leasePath=Path.Combine(source,"ecc-rec-storage.lock");
                if(File.Exists(leasePath) && (File.GetAttributes(leasePath)&FileAttributes.ReparsePoint)!=0)throw new IOException("REC storage lock is linked.");
                using(var lease=OpenRecorderFile(leasePath,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)) {
                    var files=OpenVerifiedCaptures(source);
                    try {
                        if(files.Count==0)throw new IOException("No verified REC capture is available to export.");
                        // Publish only after a complete write. A failed archive may
                        // contain private bytes, so never place it inside a summary.
                        string label=sanitized?"ECC-REC-summary-":"ECC-REC-export-";
                        string folder=Path.Combine(target,label+DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,8));
                        // Only the requested final export belongs at the selected
                        // destination. Failed and cancelled drafts stay with REC.
                        string staging=Path.Combine(source,Path.GetFileName(folder)+".partial");
                        AssertPortableWrite(source,staging);
                        if(Directory.Exists(staging))throw new IOException("Export staging already exists.");
                        Directory.CreateDirectory(staging);CheckCaptureDirectory(staging);
                        long total=0,completed=0;foreach(var file in files)total+=file.Length;
                        int lastStep=-1;var buffer=new byte[65536];
                        var summary=sanitized?new ShareSummary():null;
                        files.Sort(delegate(FileStream a,FileStream b){return StringComparer.Ordinal.Compare(a.Name,b.Name);});
                        foreach(var file in files){
                            if(sanitized)summary.BeginFile(file.Name);
                            using(var copy=sanitized?null:new FileStream(Path.Combine(staging,Path.GetFileName(file.Name)),FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                                int count;
                                while((count=file.Read(buffer,0,buffer.Length))!=0){
                                    if(sanitized)summary.Consume(buffer,count);else copy.Write(buffer,0,count);
                                    completed+=count;int step=total==0?10:(int)(completed*10/total);
                                    if(progress!=null && step!=lastStep){lastStep=step;progress(completed,total);}
                                }
                                if(sanitized)summary.EndFile();else copy.Flush(true);
                            }
                        }
                        string note=sanitized?summary.Report(files.Count,Math.Max(0,Directory.GetFiles(source).Length-files.Count-1)):
                            "PRIVATE: original ECC REC captures. May contain sensitive information. Do not share as a sanitized report. Outside automatic retention. Capture files: "+files.Count;
                        using(var output=new FileStream(Path.Combine(staging,sanitized?"ECC-REC-summary.json":"ECC-REC-export.txt"),FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                            byte[] text=System.Text.Encoding.UTF8.GetBytes(note+Environment.NewLine);
                            output.Write(text,0,text.Length);output.Flush(true);
                        }
                        AssertPortableWrite(app,target);
                        CheckCaptureDirectory(target);
                        Directory.CreateDirectory(target);
                        CheckCaptureDirectory(target);
                        if(String.Equals(Path.GetPathRoot(staging),Path.GetPathRoot(folder),StringComparison.OrdinalIgnoreCase)){
                            Directory.Move(staging,folder);
                        }else{
                            // Directory.Move cannot span volumes. Move completed
                            // files without overwrite and publish the index last.
                            if(Directory.Exists(folder))throw new IOException("Export destination already exists.");
                            Directory.CreateDirectory(folder);
                            CheckCaptureDirectory(folder);
                            if(!sanitized)foreach(var file in files){
                                string leaf=Path.GetFileName(file.Name);
                                File.Move(Path.Combine(staging,leaf),Path.Combine(folder,leaf));
                            }
                            string index=sanitized?"ECC-REC-summary.json":"ECC-REC-export.txt";
                            File.Move(Path.Combine(staging,index),Path.Combine(folder,index));
                            Directory.Delete(staging,false);
                        }
                        return folder;
                    }finally{foreach(var file in files)file.Dispose();}
                }
            }
        }
        // Classic loads its C# files as independent assemblies in several runspaces.
        // A CLR delegate avoids PowerShell callbacks on worker threads. Only fixed
        // descriptions belong here, never arguments, pasted commands or exception text.
        static readonly Action<string,string,string,long,string> classicSink=RecordClassicOperation;
        static void ConnectClassicOperations(){
            try{ AppDomain.CurrentDomain.SetData("Ecc.ClassicOperation",classicSink); }catch{}
        }
        sealed class ClassicObservation {
            internal string Outcome, Session, Detail;
            internal long At, Skipped;
        }
        static readonly ConcurrentDictionary<string,ClassicObservation> classicRecent=new ConcurrentDictionary<string,ClassicObservation>();
        static void RecordClassicOperation(string source,string action,string remedy,long started,string outcome){
            try{
                bool error=outcome=="failed" || outcome=="refused";
                if(!enabled && !error){
                    if(classicHasErrors){
                        ClassicObservation previous;
                        if(classicRecent.TryGetValue(source+"|"+action,out previous)){
                            lock(previous){previous.Outcome=outcome;}
                        }
                    }
                    return;
                }
                if(!error && outcome!="completed" && outcome!="cancelled")return;
                if(error)classicHasErrors=true;
                long now=Stopwatch.GetTimestamp();
                if(started>now || started<=0 || String.IsNullOrEmpty(source) || String.IsNullOrEmpty(action))return;
                string parent=CurrentId;
                long skipped=0;
                // Collapse only anonymous repeated samples. Never merge distinct
                // requests, a changed reason or the first recovery after a fault.
                if(String.IsNullOrEmpty(parent)){
                    var recent=classicRecent.GetOrAdd(source+"|"+action,k=>new ClassicObservation());
                    lock(recent){
                        if(recent.Session==sessionId && recent.Outcome==outcome && (!error || recent.Detail==remedy)
                           && now-recent.At<Stopwatch.Frequency){recent.Skipped++;return;}
                        if(recent.Session==sessionId)skipped=recent.Skipped;
                        recent.Skipped=0;recent.At=now;recent.Outcome=outcome;recent.Detail=remedy;recent.Session=sessionId;
                    }
                }
                string id=Interlocked.Increment(ref sequence).ToString();
                // Emit the whole observation in a single queue slot. Even under
                // backpressure the writer cannot separate a failure from its timing.
                if(enabled){
                    var entry=new Dictionary<string,object>{
                        {"source",source},{"id",id},{"parentId",parent},{"action",action},{"outcome",outcome},
                        {"DEBUG",source+" | "+action+" | terminal | attempt 1 | "+outcome},
                        {"CONTEXT",action+". "+(error?"ECC could not confirm completion.":outcome=="cancelled"?"The operation was cancelled.":"The operation completed.")},
                        {"PERF",new Dictionary<string,object>{{"executionMs",Ms(now-started)},{"skipped",skipped},{"queueFullDrops",Interlocked.Read(ref queueFullDrops)},{"programDrops",Interlocked.Read(ref classicProgramDrops)}}}
                    };
                    if(error)entry["ERROR"]=remedy;
                    Event("classic_operation",entry);
                }
                // An operator still needs the corrective step when REC is off.
                // Never re-enter the file writer or wait on a synchronized state.
                if(error){
                    var output=classicProgramLog;
                    if(output!=null && output.Count<4096)
                        output.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"][ERROR]["+source+" #"+id+"] "+action+". "+remedy);
                    else Interlocked.Increment(ref classicProgramDrops);
                }
            }catch{} // A damaged or closing recorder must never replace the result.
        }
        static long classicProgramDrops;
        static volatile bool classicHasErrors;
        static volatile ConcurrentQueue<string> classicProgramLog;
        public static bool OwnsClassicLog(object candidate){
            return candidate!=null && Object.ReferenceEquals(classicProgramLog,candidate);
        }

        // Called by the Settings worker. Read only this session's counters, never a prior file.
        public static string ActiveCaptureSummary(string directory) {
            long at=Stopwatch.GetTimestamp();
            try{
                var summary=ReadActiveSummary(directory);
                if(summary!=null)RecordClassicOperation("Diagnostics.cs","Read the active recording summary","",at,"completed");
                return summary;
            }catch{
                RecordClassicOperation("Diagnostics.cs","Read the active recording summary","Settings could not read counters for the recording directory. Check the local Logs folder and reopen Recording to verify the current session.",at,"failed");
                throw;
            }
        }
        static string ReadActiveSummary(string directory) {
            lock(lifecycle) {
                if(!enabled || basePath==null || !String.Equals(Path.GetDirectoryName(basePath),Path.GetFullPath(directory),StringComparison.OrdinalIgnoreCase)) return null;
                SampleProgress samples=sampleProgress;
                double used=Interlocked.Read(ref retainedBytes)/1048576.0;
                long cap=(long)maxBytes*maxSegments/1048576;
                double seconds=Ms(Stopwatch.GetTimestamp()-sessionClock)/1000.0;
                string rate=seconds<60 ? "Rate pending" : String.Format("{0:N1} MiB/h average",used*3600/seconds);
                string size=used>0 && used<0.1 ? "<0.1" : used.ToString("N1");
                string coverage=samples==null ? "No samples yet" : samples.Count==1 ?
                    "One sample at "+samples.Last+" (gaps possible)" :
                    String.Format("{0} samples, {1} to {2} UTC (gaps possible)", samples.Count,
                        samples.First.Substring(0,19).Replace('T',' '), samples.Last.Substring(0,19).Replace('T',' '));
                return String.Format("REC active (buffered) at last check, {0} of {1} MiB. {2}.\r\n{3}.",size,cap,rate,coverage);
            }
        }
        public static long StoredCaptureBytes(string directory) {
            lock(lifecycle){
                string source=Path.GetFullPath(directory);
                if(basePath!=null && String.Equals(Path.GetDirectoryName(basePath),source,StringComparison.OrdinalIgnoreCase) && (enabled || (recorder!=null && recorder.IsAlive)))return Interlocked.Read(ref retainedBytes);
                CheckCaptureDirectory(source);if(!Directory.Exists(source))return 0;
                string path=Path.Combine(source,"ecc-rec-storage.lock");
                if(File.Exists(path) && (File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new RecorderStorageException("REC storage lock is linked.");
                using(var lease=OpenRecorderFile(path,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)){
                    var files=OpenVerifiedCaptures(source);
                    try{long bytes=0;foreach(var file in files)bytes+=file.Length;return bytes;}
                    finally{foreach(var file in files)file.Dispose();}
                }
            }
        }

        public static void BindState(IDictionary state) {
            ConnectClassicOperations();
            try{classicProgramLog=state==null?null:state["LogQueue"] as ConcurrentQueue<string>;}catch{classicProgramLog=null;}
            lock(pendingRecorderNotices){
                shared = state;
                try{PublishRecorderNotices();}catch{ } // Logging cannot prevent startup.
            }
        }
        public static void AttachUi(Form form) {
            if (!enabled || form == null) return;
            StopUiPulse();
            uiThread = GetCurrentThreadId(); uiReady = false;
            uiMessageCount=previousPulseMessageCount=lastNonTimerMessageAt=0;lastNonTimerMessage=0;
            lock(uiWorkGate){recentUiWork.Clear();}
            pulseGc0=GC.CollectionCount(0);pulseGc1=GC.CollectionCount(1);pulseGc2=GC.CollectionCount(2);
            pulseCpuAvailable=ReadUiCpu(out pulseKernelTime,out pulseUserTime);
            uiRetention=null;nextUiRetention=0;
            pauseProbe=new PauseProbe(form);
            if (!filterInstalled) { Application.AddMessageFilter(new WindowObserver()); filterInstalled = true; }
            pulse = new System.Windows.Forms.Timer(); pulse.Interval = 250;
            pulse.Tick += delegate {
                long now = Stopwatch.GetTimestamp();
                long kernel=0,user=0;bool cpuAvailable=enabled && ReadUiCpu(out kernel,out user);
                if(!cpuAvailable){kernel=0;user=0;}
                long cpuAt=Stopwatch.GetTimestamp(),oldCpuAt=pulseCpuAt;
                long old = Interlocked.Exchange(ref heartbeat, now);
                double cpuInterval=oldCpuAt==0?0:Ms(cpuAt-oldCpuAt);
                double kernelDelta=(kernel-pulseKernelTime)/10000.0,userDelta=(user-pulseUserTime)/10000.0;
                bool cpuContextValid=cpuAvailable&&pulseCpuAvailable&&old!=0&&oldCpuAt!=0&&kernelDelta>=0&&userDelta>=0&&
                    Math.Abs(cpuInterval-Ms(now-old))<=50&&kernelDelta+userDelta<=cpuInterval+32;
                object kernelMs=cpuContextValid?(object)Math.Round(kernelDelta,3):null;
                object userMs=cpuContextValid?(object)Math.Round(userDelta,3):null;
                // Publish baselines before window/property callbacks can reenter.
                pulseKernelTime=kernel;pulseUserTime=user;pulseCpuAvailable=cpuAvailable;pulseCpuAt=cpuAt;
                int gc0=GC.CollectionCount(0),gc1=GC.CollectionCount(1),gc2=GC.CollectionCount(2);
                int deltaGc0=gc0-pulseGc0,deltaGc1=gc1-pulseGc1,deltaGc2=gc2-pulseGc2;
                pulseGc0=gc0;pulseGc1=gc1;pulseGc2=gc2;
                long messageCount=uiMessageCount,messagesSincePulse=messageCount-previousPulseMessageCount;
                previousPulseMessageCount=messageCount;
                if (uiReady && old != 0) {
                    long gap = (long)Ms(now - old);
                    Interlocked.Exchange(ref maxGap, Math.Max(Interlocked.Read(ref maxGap), gap));
                    if (gap >= 750) {
                        Event("ui_gap", new Dictionary<string, object>{{"gapMs", gap}, {"activeSpan", CurrentId},
                            {"completedUiWork",UiWorkSince(old)},{"gen0Collections",deltaGc0},
                            {"gen1Collections",deltaGc1},{"gen2Collections",deltaGc2},
                            {"messagesSincePreviousPulse",messagesSincePulse},{"lastNonTimerMessage",lastNonTimerMessage},
                            {"lastNonTimerMessageAgeMs",lastNonTimerMessageAt==0?null:(object)Math.Round(Ms(now-lastNonTimerMessageAt),3)},
                            {"windowVisible",form.Visible},{"windowOpacity",form.Opacity},{"windowState",form.WindowState.ToString()},{"windowFocused",form.ContainsFocus},
                            {"uiThreadKernelMs",kernelMs},{"uiThreadUserMs",userMs},{"uiThreadCpuContextValid",cpuContextValid},{"uiThreadCpuIntervalMs",oldCpuAt==0?null:(object)Math.Round(cpuInterval,3)}});
                        // A human timing warning is independent of REC. A gap
                        // cannot confirm that the recorder captured this interval.
                        if(DebugLoggingEnabled && (lastUiGapNotice==0 || Ms(now-lastUiGapNotice)>=15000)){
                            lastUiGapNotice=now;
                            try{
                                var output=shared==null?null:shared["LogQueue"] as ConcurrentQueue<string>;
                                if(output!=null)output.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"][WARN][Responsiveness] UI heartbeat gap "+gap+"ms. If REC was running, check UI activity and garbage collection around this time. The gap alone does not identify the cause.");
                            }catch{}
                        }
                    }
                }
                if(enabled && now>=nextUiRetention){PublishUiRetention(now);nextUiRetention=now+15*Stopwatch.Frequency;}
                uiReady = true;
            };
            shownHandler = delegate {
                ResetUiPulseBaseline(); uiReady = true; pulse.Start();
                Event("ui_ready", new Dictionary<string, object>{{"uiThreadId", uiThread},{"windowOpacity",form.Opacity}});
            };
            form.Shown += shownHandler;
            attachedForm=form;
            if(form.Visible){ResetUiPulseBaseline();uiReady=true;pulse.Start();}
            closedHandler=delegate { StopUiPulse(); Event("ui_closed", null); };
            form.FormClosed += closedHandler;
        }

        public static DiagnosticSpan Begin(string name, string location, string parentId) {
            if (!enabled) return null;
            var span = new DiagnosticSpan {
                // PowerShell binds $null string arguments as empty strings.
                Id = Interlocked.Increment(ref sequence).ToString(), ParentId = String.IsNullOrEmpty(parentId) ? CurrentId : parentId,
                Name = name, Location = location, Started = Stopwatch.GetTimestamp(), Previous = current,
                Outcome = "completed_without_reported_result"
            };
            current = span;
            if (name.StartsWith("worker:", StringComparison.Ordinal)) Interlocked.Increment(ref activeWorkers);
            if (GetCurrentThreadId() == uiThread) activeUiSpan = span.Id;
            Event("span_start", new Dictionary<string, object>{{"id", span.Id}, {"parentId", span.ParentId}, {"name", name}, {"location", location}});
            return span;
        }

        public static DiagnosticSpan BeginUi(object sender, string action, string location) {
            var c = sender as Control;
            string actionName=c is ButtonBase && action=="Click" && loggedButtons.Contains(c.Text)?c.Text:null;
            if(!enabled && actionName==null)return null;
            string name = action;
            if (c != null) {
                name += ":" + c.GetType().Name + ":" + c.Name;
                // Text is safe only for fixed button/tab captions. Never read edit values.
                if (c is ButtonBase) name += ":" + (loggedButtons.Contains(c.Text)?c.Text:"<dynamic>");
                var tab = c as TabControl;
                if (tab != null && tab.SelectedTab != null) name += ":" + tab.SelectedTab.Text;
            }
            var span = Begin(name, location, null);
            if(span==null && actionName!=null){
                span=new DiagnosticSpan { Id=Interlocked.Increment(ref sequence).ToString(),ParentId=CurrentId,Name=name,Started=Stopwatch.GetTimestamp(),Previous=current };
                current=span; // Retain action-to-operation correlation with REC off.
            }
            if (span != null) span.Outcome = "handler_returned";
            if(actionName!=null && span!=null){span.UiActionName=actionName;if(DebugLoggingEnabled)ActionLog(actionName+" requested (action "+span.Id+").",false,true);}
            if (c is ButtonBase || c is Panel || c is Label) {
                var prefix = c.Tag as string;
                if (prefix == null && c.Parent != null) prefix = c.Parent.Tag as string;
                Profile(prefix);
            }
            return span;
        }

        public static void Result(DiagnosticSpan span, object success, string resultType) {
            if (!enabled) return;
            if (span == null) span = current;
            string outcome = success is bool ? ((bool)success ? "reported_success" : "reported_failure") : "no_success_contract";
            if (span != null && span.Outcome != "reported_failure" && span.Outcome != "exception") span.Outcome = outcome;
            Event("operation_result", new Dictionary<string, object>{{"id", span == null ? CurrentId : span.Id}, {"outcome", outcome}, {"resultType", resultType}});
        }
        public static void ResultObject(DiagnosticSpan span, object value) {
            if (!enabled) return;
            object success = null;
            try {
                var dictionary = value as IDictionary;
                if (dictionary != null && dictionary.Contains("Success")) success = dictionary["Success"];
                else if (value != null) {
                    var property = PSObject.AsPSObject(value).Properties["Success"];
                    if (property != null) success = property.Value;
                }
            } catch { }
            Result(span, success is bool ? success : null, value == null ? "null" : value.GetType().Name);
        }
        public static void Error(DiagnosticSpan span, string errorType, string errorId) {
            if (span != null) span.Outcome = "exception";
            if (!enabled) return;
            // PowerShell's FullyQualifiedErrorId can contain the original thrown text.
            Event("exception", new Dictionary<string, object>{{"id", span == null ? CurrentId : span.Id}, {"errorType", errorType}});
        }
        public static void End(DiagnosticSpan span) {
            if (span == null || Interlocked.Exchange(ref span.Ended,1)!=0) return;
            long ended=Stopwatch.GetTimestamp();
            RememberUiWork(span.Name,Ms(ended-span.Started),ended);
            if(span.UiActionName!=null && !span.UiActionEnded){
                span.UiActionEnded=true;
                bool failed=span.Outcome=="exception" || span.Outcome=="reported_failure";
                if(DebugLoggingEnabled)ActionLog(span.UiActionName+" (action "+span.Id+"): "+(failed?"handler reported failure":"handler returned")+" after "+Math.Round(Ms(Stopwatch.GetTimestamp()-span.Started),1).ToString(System.Globalization.CultureInfo.InvariantCulture)+"ms. Queued work has separate operation results.",failed,true);
                else if(failed)ActionLog(span.UiActionName+": handler reported failure.",true);
            }
            if (span.Name.StartsWith("worker:", StringComparison.Ordinal)) Interlocked.Decrement(ref activeWorkers);
            Event("span_end", new Dictionary<string, object>{{"id", span.Id}, {"parentId", span.ParentId}, {"name", span.Name},
                {"location", span.Location}, {"elapsedMs", Math.Round(Ms(Stopwatch.GetTimestamp() - span.Started), 3)}, {"outcome", span.Outcome}});
            if (span.ContainsWindow) Event("modal_timing", new Dictionary<string, object>{{"id", span.Id}, {"firstWindowPaintMs", span.FirstWindowPaintMs}, {"elapsedIncludesUserInteraction", true}});
            if (current == span) { current = span.Previous; if (GetCurrentThreadId() == uiThread) activeUiSpan = CurrentId; }
        }
        public static void ManagedOperation(string operationId, string parentId, string state) {
            ManagedOperation(operationId,parentId,state,null);
        }
        public static void ManagedOperation(string operationId, string parentId, string state, string pendingCleanupType) {
            ManagedOperation(operationId,parentId,state,pendingCleanupType,null,null,null);
        }
        public static void ManagedOperation(string operationId,string parentId,string state,string pendingCleanupType,string workerState,double? queueWaitMs,double? totalMs) {
            if (!enabled) return;
            try {
                Guid parsed;
                if (!Guid.TryParseExact(operationId, "N", out parsed)) return;
                if (state != "Queued" && state != "Succeeded" && state != "Failed" && state != "Cancelled" && state != "Completed") return;
                long parent;
                if (!String.IsNullOrEmpty(parentId) && (!Int64.TryParse(parentId, out parent) || parent <= 0)) parentId = null;
                var fields=new Dictionary<string, object>{{"operationId", operationId}, {"parentId", parentId}, {"state", state}};
                // A callback can turn a successful write into a failed display.
                // Keep both outcomes on the one terminal row, even if the UI
                // observer failed. Never attach the operation's private payload.
                fields["source"]="Operations.psm1";
                fields["stage"]=state=="Queued"?"admission":"terminal";
                fields["attempt"]=1;
                fields["DEBUG"]="Operation manager";
                if(state=="Queued")fields["CONTEXT"]="ECC accepted the work. It is waiting for a worker.";
                else {
                    if(workerState!="Succeeded" && workerState!="Completed" && workerState!="Failed" && workerState!="Cancelled")workerState=null;
                    fields["workerState"]=workerState;
                    fields["CONTEXT"]=state=="Cancelled"?"ECC recorded cancellation. Check for partial changes before retrying.":
                        state=="Completed"?"The worker returned without confirming success.":
                        state=="Succeeded"?"The worker reported success. Display delivery is recorded separately.":
                        workerState=="Succeeded" || workerState=="Completed"?"The worker returned before result handling failed. Earlier changes may remain.":
                        "The operation failed. ECC has not verified a rollback.";
                    if(state=="Failed")fields["ERROR"]=workerState=="Succeeded" || workerState=="Completed"?
                        "Result handling failed after the worker returned. Open Operations and check the affected item before repeating the action.":
                        "The operation did not confirm success. Open Operations and check the last completed step and current state before retrying.";
                    // The stopwatch stops before UI delivery. A service failure
                    // before dispatch can leave the queue boundary unknown.
                    if(totalMs.HasValue && totalMs.Value>=0 && !Double.IsInfinity(totalMs.Value)){
                        if(!queueWaitMs.HasValue || !(queueWaitMs.Value>=0 && queueWaitMs.Value<=totalMs.Value))queueWaitMs=null;
                        fields["PERF"]=new Dictionary<string,object>{{"scope","admission_to_worker_finish"},{"queueWaitMs",queueWaitMs},
                            {"executionMs",totalMs-queueWaitMs},{"totalMs",totalMs},{"dispatchRetries",0}};
                    }
                }
                // Snapshot cleanup uncertainty on the same terminal row. A later
                // release attempt must never publish a second worker result.
                if(state!="Queued" && !String.IsNullOrEmpty(pendingCleanupType)){
                    fields["pipelineReleasePending"]=true;
                    switch(pendingCleanupType){
                        case "System.IO.IOException":case "System.InvalidOperationException":case "System.ObjectDisposedException":
                            fields["pipelineCleanupErrorType"]=pendingCleanupType;break;
                        default:fields["pipelineCleanupErrorType"]="other";break;
                    }
                }
                Event("managed_operation",fields);
            } catch { } // Diagnostic metadata must never change operation delivery.
        }
        public static void ManagedOperationUi(string operationId,string parentId,string workerState,string outcome,double elapsed,string errorType,DateTime startedUtc) {
            if(!enabled || Double.IsNaN(elapsed) || Double.IsInfinity(elapsed) || elapsed<0)return;
            try{
                Guid parsed;long parent;
                if(!Guid.TryParseExact(operationId,"N",out parsed))return;
                if(outcome!="callback_returned" && outcome!="apply_failed" && outcome!="discard_returned" && outcome!="discard_failed" && outcome!="owner_closed" && outcome!="no_apply_callback")return;
                if(workerState!="Succeeded" && workerState!="Failed" && workerState!="Cancelled" && workerState!="Completed")return;
                if(!String.IsNullOrEmpty(parentId) && (!Int64.TryParse(parentId,out parent) || parent<=0))parentId=null;
                // Fixed outcome/type only: never repeat callback errors, command text,
                // profile data or worker payloads into REC. This measures callback
                // execution/cleanup, not queue wait, disk work or native painting.
                bool failed=outcome=="apply_failed" || outcome=="discard_failed";
                switch(errorType){
                    case "System.IO.IOException":case "System.InvalidOperationException":case "System.ObjectDisposedException":
                    case "System.UnauthorizedAccessException":case "System.OperationCanceledException":
                    case "System.Management.Automation.RuntimeException":case "System.Management.Automation.MethodInvocationException":
                    case "System.Management.Automation.CmdletInvocationException":break;
                    default:errorType="other";break;
                }
                string context;
                switch(outcome){
                    case "apply_failed":context="ECC consumed the worker result. Display changes may be partial. The callback will not run again.";break;
                    case "discard_failed":context="The view closed. ECC tried to release the discarded result. Release remains unconfirmed.";break;
                    case "discard_returned":context="The view closed. The cleanup callback returned without displaying the result.";break;
                    case "owner_closed":context="The view closed before ECC could display the worker result.";break;
                    case "no_apply_callback":context="No display callback was registered for this result.";break;
                    default:context="The display callback returned. Screen painting remains unverified.";break;
                }
                var fields=new Dictionary<string,object>{{"operationId",operationId},{"parentId",parentId},{"workerState",workerState},{"outcome",outcome},
                    {"startedAtUtc",startedUtc.ToUniversalTime().ToString("o")},{"elapsedMs",Math.Round(elapsed,3)},{"errorType",failed?errorType:null},
                    {"DEBUG","Operations.psm1:Update-EccOperations"},{"stage","result_delivery"},{"attempt",1},{"CONTEXT",context},
                    {"PERF",new Dictionary<string,object>{{"executionMs",Math.Round(elapsed,3)},{"callbackRetries",0}}}};
                if(failed)fields["ERROR"]=outcome=="apply_failed"?
                    "The display callback threw before returning. Open Operations, select this result and verify the affected item before repeating any action.":
                    "Cleanup threw before returning. Open Operations and check for pending cleanup before starting another operation.";
                Event("managed_operation_ui",fields);
            }catch{}
        }
        public static LogDeliveryTrace BeginLogDelivery() {
            if(!enabled)return null;
            if(deliveryTrace==null)deliveryTrace=new LogDeliveryTrace();
            deliveryTrace.Reset();return deliveryTrace;
        }
        // The UI owner coalesces failures/recovery and slow updates. This evidence
        // is independent of human Debug, queue admission and disk persistence.
        public static void LogAppend(string surface,string transition,LogAppendOutcome result,long episodeFailures) {
            if(!enabled || result==null)return;
            if(surface!="program" && surface!="discord" && surface!="game" && surface!="history" && surface!="other")return;
            if(transition!="failed" && transition!="recovered" && transition!="")return;
            if(result.Status!="appended" && result.Status!="partial" && result.Status!="unknown" && result.Status!="failed" && result.Status!="unavailable")return;
            if(result.Stage!="target" && result.Stage!="capture" && result.Stage!="prepare" && result.Stage!="append" && result.Stage!="trim" && result.Stage!="restore" && result.Stage!="text_length" && result.Stage!="complete")return;
            try {
                Event("ui_log_append",new Dictionary<string,object>{{"appendId",result.Id},{"parentId",CurrentId},{"surface",surface},{"transition",transition},
                    {"startedAtUtc",result.StartedUtc.ToString("o")},{"elapsedMs",Math.Round(result.ElapsedMs,3)},
                    {"captureMs",Math.Round(result.CaptureMs,3)},{"appendMs",Math.Round(result.AppendMs,3)},
                    {"trimMs",Math.Round(result.TrimMs,3)},{"restoreMs",Math.Round(result.RestoreMs,3)},
                    {"otherMs",Math.Round(Math.Max(0,result.ElapsedMs-result.CaptureMs-result.AppendMs-result.TrimMs-result.RestoreMs),3)},
                    {"outcome",result.Status},{"stage",result.Stage},{"appendAttempted",result.AppendAttempted},{"appendConfirmed",result.AppendConfirmed},
                    {"errorType",AppendErrorKind(result.ErrorType)},{"cleanupErrorType",AppendErrorKind(result.CleanupErrorType)},
                    {"episodeFailures",Math.Max(0,episodeFailures)}});
            }catch{}
        }
        // Called by the existing UI logging owner, never the IO worker. Inputs
        // are fixed categories and scalar counters, independent of human Debug.
        static Dictionary<string,object> SafeWriterAppendMetadata(IDictionary<string,object> input) {
            // Append outcomes contain fixed scalar facts only. The API never
            // serializes a caller's dictionary, stream, exception or queued line.
            if(input==null)return null;
            try {
                object value;var data=new Dictionary<string,object>();
                foreach(string key in new[]{"Attempt","WorkId","PreviousWorkId","Record"}){
                    if(!input.TryGetValue(key,out value)||!(value is long)||(long)value<(key=="PreviousWorkId"?0:1))return null;data[key]=value;
                }
                foreach(string key in new[]{"Outcome","Stage","OriginalStage"}){
                    if(!input.TryGetValue(key,out value)||!(value is string))return null;string text=(string)value;
                    if(key=="Outcome"&&text!="appended"&&text!="failed"&&text!="replay_blocked")return null;
                    if(key!="Outcome"&&text!="prepare"&&text!="write"&&text!="flush"&&text!="rollback"&&text!="cleanup"&&text!="complete")return null;data[key]=text;
                }
                foreach(string key in new[]{"PrimaryErrorType","RollbackErrorType","CleanupErrorType"}){
                    if(!input.TryGetValue(key,out value))return null;
                    if(value!=null&&(!(value is string)||((string)value!="access_denied"&&(string)value!="io"&&(string)value!="invalid_operation"&&(string)value!="win32"&&(string)value!="other")))return null;data[key]=value;
                }
                foreach(string key in new[]{"PrimaryErrorCode","RollbackErrorCode","CleanupErrorCode"}){if(!input.TryGetValue(key,out value)||!(value is int)||(int)value<0||(int)value>65535)return null;data[key]=value;}
                foreach(string key in new[]{"Cancelled","Resumed","WriteAttempted","WriteReturned","CommitReturned","RollbackReturned","CleanupReturned","StreamRetained","ReplayBlocked","Completed","PreviousWriteAttempted","PreviousCommitReturned","PreviousRollbackReturned","PreviousCleanupReturned"}){if(!input.TryGetValue(key,out value)||!(value is bool))return null;data[key]=value;}
                foreach(string key in new[]{"StartedUtc","FinishedUtc"}){if(!input.TryGetValue(key,out value)||!(value is DateTime))return null;data[key]=((DateTime)value).ToUniversalTime().ToString("o");}
                foreach(string key in new[]{"ElapsedMs","PrepareMs","WriteMs","FlushMs","RollbackMs","CleanupMs","PreviousRollbackMs","PreviousCleanupMs"}){
                    if(!input.TryGetValue(key,out value))return null;if(value==null){if(key=="ElapsedMs")return null;data[key]=null;continue;}
                    if(!(value is double)||Double.IsNaN((double)value)||Double.IsInfinity((double)value)||(double)value<0)return null;data[key]=Math.Round((double)value,3);
                }
                return data;
            }catch{return null;}
        }
        static Dictionary<string,object> SafeWriterTrimMetadata(IDictionary<string,object> input) {
            // Reconstruct an allowlisted scalar schema. Never serialize an
            // arbitrary caller dictionary, exception, path or retained line.
            if(input==null)return null;
            try {
                object value;var data=new Dictionary<string,object>();
                if(!input.TryGetValue("Attempt",out value) || !(value is long) || (long)value<1)return null;data["attempt"]=value;
                foreach(string key in new[]{"Outcome","Stage"}){
                    if(!input.TryGetValue(key,out value) || !(value is string))return null;string text=(string)value;
                    if(key=="Outcome" && text!="unchanged" && text!="trimmed" && text!="failed" && text!="cleanup_failed")return null;
                    if(key=="Stage" && text!="previous_cleanup" && text!="prepare" && text!="write" && text!="replace" && text!="cleanup" && text!="complete")return null;
                    data[key=="Outcome"?"outcome":"stage"]=text;
                }
                foreach(string key in new[]{"PrimaryErrorType","CleanupErrorType"}){
                    if(!input.TryGetValue(key,out value))return null;
                    if(value!=null && (!(value is string) || ((string)value!="access_denied" && (string)value!="io" && (string)value!="invalid_operation" && (string)value!="win32" && (string)value!="other")))return null;
                    data[key]=value;
                }
                foreach(string key in new[]{"PrimaryErrorCode","CleanupErrorCode"}){
                    if(!input.TryGetValue(key,out value) || !(value is int) || (int)value<0 || (int)value>65535)return null;data[key]=value;
                }
                foreach(string key in new[]{"Cancelled","PreviousCleanupAttempted","PreviousCleanupReturned","WriteReturned","ReplacementReturned","CleanupAttempted","CleanupReturned","TemporaryRetained"}){
                    if(!input.TryGetValue(key,out value) || !(value is bool))return null;data[key]=value;
                }
                foreach(string key in new[]{"StartedUtc","FinishedUtc"}){
                    if(!input.TryGetValue(key,out value) || !(value is DateTime))return null;data[key]=((DateTime)value).ToUniversalTime().ToString("o");
                }
                // Preserve wall-clock observations even across a clock change;
                // elapsed/phase durations below come from the monotonic clock.
                foreach(string key in new[]{"ElapsedMs","PreviousCleanupMs","PrepareMs","WriteMs","ReplaceMs","CleanupMs"}){
                    if(!input.TryGetValue(key,out value))return null;
                    if(value==null){if(key=="ElapsedMs")return null;data[key]=null;continue;}
                    if(!(value is double) || Double.IsNaN((double)value) || Double.IsInfinity((double)value) || (double)value<0)return null;data[key]=Math.Round((double)value,3);
                }
                return data;
            }catch{return null;}
        }
        public static void WriterHealth(string owner,string state,long writer,long revision,string kind,string stage,string errorType,int code,DateTime started,DateTime at,double? elapsed,long failures,long recoveries,long attempts,int pending,long persisted,long missed,int? workerThread) {
            WriterHealth(owner,state,writer,revision,kind,stage,errorType,code,started,at,elapsed,failures,recoveries,attempts,pending,persisted,missed,workerThread,null);
        }
        public static void WriterHealth(string owner,string state,long writer,long revision,string kind,string stage,string errorType,int code,DateTime started,DateTime at,double? elapsed,long failures,long recoveries,long attempts,int pending,long persisted,long missed,int? workerThread,IDictionary<string,object> trim) {
            if(!enabled || (owner!="bot" && owner!="program"))return;
            if(state!="running" && state!="blocked" && state!="not_started" && state!="start_failed" && state!="draining" && state!="drained" && state!="released" && state!="maintenance_paused" && state!="maintenance_wait" && state!="stopped_unconfirmed")return;
            if(kind!="failure" && kind!="recovery" && kind!="started" && kind!="stop_requested" && kind!="worker_ended" && kind!="released")return;
            if(stage!="start" && stage!="append" && stage!="trim" && stage!="storage_lease" && stage!="maintenance_release" && stage!="drain" && stage!="release")return;
            if(errorType!=null && errorType!="access_denied" && errorType!="io" && errorType!="invalid_operation" && errorType!="win32")errorType="other";
            try{var data=new Dictionary<string,object>{{"owner",owner},{"observedState",state},{"writerId",writer},{"revision",revision},
                {"transition",kind},{"phase",stage},{"errorType",errorType},{"errorCode",code},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"transitionAtUtc",at.ToUniversalTime().ToString("o")},
                {"elapsedMs",elapsed.HasValue && !Double.IsNaN(elapsed.Value) && !Double.IsInfinity(elapsed.Value) && elapsed.Value>=0?(object)Math.Round(elapsed.Value,3):null},
                {"durationMeaning",kind=="failure"?"failed_execution":kind=="recovery"?"outage":"lifecycle_call_or_unmeasured"},
                {"failureEpisodes",failures},{"recoveryEpisodes",recoveries},{"failedAttempts",attempts},{"pendingEntries",pending},{"persistedEntries",persisted},{"missedTransitions",missed},{"workerThreadId",workerThread}};
                object operation;
                if(trim!=null&&trim.TryGetValue("Operation",out operation)&&operation is string&&(string)operation=="append"){
                    var safeAppend=SafeWriterAppendMetadata(trim);if(safeAppend!=null)data["append"]=safeAppend;
                }else{var safeTrim=SafeWriterTrimMetadata(trim);if(safeTrim!=null)data["trim"]=safeTrim;}
                Event("log_writer_health",data);
            }catch{}
        }
        public static void LogReaderHealth(string reader,long revision,string outcome,string reason,int thread,DateTime started,DateTime finished,double elapsed,int acquired,int restored,int inputBytes,int cursorBytes,long backlog,int buffered) {
            Guid identity;
            if(!enabled||!Guid.TryParseExact(reader,"N",out identity)||revision<1||thread<1)return;
            if((outcome!="failed"&&outcome!="recovered")||(reason!="read"&&reason!="encoding"&&reason!="overlong"))return;
            if(Double.IsNaN(elapsed)||Double.IsInfinity(elapsed)||elapsed<0||acquired<0||restored<0||inputBytes<0||cursorBytes<0||backlog<0||buffered<0)return;
            try {Event("log_reader_health",new Dictionary<string,object>{{"readerId",reader},{"revision",revision},{"outcome",outcome},{"reason",reason},{"threadId",thread},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"finishedAtUtc",finished.ToUniversalTime().ToString("o")},{"visitMs",Math.Round(elapsed,3)},
                {"acquiredCompleteLines",acquired},{"restoredCompleteLines",restored},{"inputBytesReturned",inputBytes},{"cursorBytesCommitted",cursorBytes},{"unreadFileBytes",backlog},{"bufferedCharacters",buffered},{"parentId",CurrentId}});}catch{}
        }
        public static void LaunchModelOutcome(string phase,string outcome,string failureType,bool modelAvailable,bool rawPreserved) {
            if(!enabled)return;
            switch(phase){case "initial":case "defaults":case "final":break;default:return;}
            switch(outcome){case "model_ready":case "raw_preserved":case "rebuild_failed":case "not_requested":break;default:return;}
            switch(failureType){case "none":case "invalid_operation":case "object_disposed":case "cancelled":case "other":break;default:return;}
            // Raw preservation uses a real model object too. A failed rebuild
            // may retain an earlier model; neither case is a ready rebuild.
            if((outcome=="model_ready"||outcome=="raw_preserved")&&!modelAvailable)return;
            if((outcome=="raw_preserved")!=rawPreserved)return;
            if(outcome=="not_requested"&&modelAvailable)return;
            try{Event("launch_model_outcome",new Dictionary<string,object>{{"phase",phase},{"outcome",outcome},{"failureType",failureType},{"modelAvailable",modelAvailable},{"rawPreserved",rawPreserved},{"persistence","not_assessed"},{"serverStarted",false},{"parentId",CurrentId}});}catch{}
        }
        public static void LaunchRollbackOutcome(IDictionary receipt) {
            if(receipt==null||(!enabled&&!DebugLoggingEnabled))return;
            try{
                Guid id,owner;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["ownerId"] is string)||!Guid.TryParse((string)receipt["ownerId"],out owner))return;
                string role=receipt["role"] as string;if(role!="server"&&role!="fika")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"ownerId",owner.ToString("N")},{"role",role},{"parentId",CurrentId},{"kernelReleaseVerified",false},{"resultBoundary","owned_wait_and_release_calls"},{"durationBoundary","rollback_stop_wait_release_calls"}};
                var stops=new[]{"not_attempted","returned_true","returned_false","threw"};
                var allowed=new Dictionary<string,string[]>{{"jobStop",stops},{"processStop",stops},{"wait",new[]{"not_created","unavailable","signaled","previously_signaled","timeout","failed","unexpected","threw"}},{"release",new[]{"not_attempted","returned","failed"}},{"setupRelease",new[]{"not_attempted","returned","failed"}}};
                foreach(var item in allowed){string value=receipt[item.Key] as string;if(value==null||Array.IndexOf(item.Value,value)<0)return;row[item.Key]=value;}
                foreach(string key in new[]{"processCreated","exitObserved","ownerRetained"}){if(!(receipt[key] is bool))return;row[key]=receipt[key];}
                if((bool)row["exitObserved"]!=((string)row["wait"]=="signaled"||(string)row["wait"]=="previously_signaled"))return;
                if(!(bool)row["processCreated"]&&(bool)row["exitObserved"])return;
                DateTime exitUtc;if(receipt["exitObservedUtc"]!=null){if(!(bool)row["exitObserved"]||!(receipt["exitObservedUtc"] is string)||!DateTime.TryParseExact((string)receipt["exitObservedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out exitUtc)||exitUtc.Kind!=DateTimeKind.Utc)return;}else if((bool)row["exitObserved"])return;row["exitObservedUtc"]=receipt["exitObservedUtc"];
                object count=receipt["cleanupFailures"];if(!(count is int)&&!(count is long))return;long failures=Convert.ToInt64(count);if(failures<0)return;row["cleanupFailures"]=failures;
                object elapsed=receipt["elapsedMs"];if(!(elapsed is double)||Double.IsNaN((double)elapsed)||Double.IsInfinity((double)elapsed)||(double)elapsed<0)return;row["elapsedMs"]=elapsed;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("launch_rollback_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Failed suspended launch rollback: role="+role+", job/process termination="+row["jobStop"]+"/"+row["processStop"]+", owned wait="+row["wait"]+", release/setup release="+row["release"]+"/"+row["setupRelease"]+", retained owner="+row["ownerRetained"]+", cleanup failures="+failures+", rollback stop/wait/release elapsedMs="+elapsed+". The original launch error remains separate. Final setup cleanup and the full launch are outside this duration. Failed termination, timeout and throwing cleanup cannot establish release; returned release calls do not independently certify kernel resource release.",false,true);}catch{}
            }catch{}
        }
        public static void ServerDiscoveryOutcome(IDictionary receipt) {
            if(receipt==null)return;
            try{
                Guid id,observer;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string role=receipt["role"] as string,notice=receipt["notice"] as string;
                if(Array.IndexOf(new[]{"ports","live","sync","status","monitor"},role)<0)return;
                if(notice!="none"&&notice!="first_issue"&&notice!="summary"&&notice!="later_return")return;
                if(!(receipt["normalNotice"] is bool)||!(receipt["uncertain"] is bool))return;
                bool normal=(bool)receipt["normalNotice"];if(normal&&notice=="none")return;
                if(!enabled&&!DebugLoggingEnabled&&!normal)return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"role",role},{"notice",notice},{"normalNotice",normal},{"uncertain",receipt["uncertain"]},{"parentId",CurrentId},{"independentExitVerified",false},{"identityRevalidated",false},{"counterBoundary","existing_probe_observations"},{"episodeScope","observer_role_aggregate"}};
                var allowed=new Dictionary<string,string[]>{
                    {"phase",new[]{"prepare","config","native_query","fallback","process_lookup","identity","reconcile"}},
                    {"outcome",new[]{"returned","failed"}},
                    {"decision",new[]{"not_assessed","not_configured","not_observed","observed_candidate","excluded","ambiguous","unconfirmed","native_adapter"}},
                    {"tcp",new[]{"not_requested","returned","failed","unavailable"}},
                    {"udp",new[]{"not_requested","returned","failed","unavailable"}},
                    {"fallback",new[]{"not_requested","returned","failed","nonzero","status_unknown"}}
                };
                foreach(var item in allowed){string value=receipt[item.Key] as string;if(value==null||Array.IndexOf(item.Value,value)<0)return;row[item.Key]=value;}
                object exit=receipt["fallbackExit"];if(exit!=null&&!(exit is int)&&!(exit is long))return;row["fallbackExit"]=exit;
                foreach(string key in new[]{"config_failed","native_queries","native_failed","native_unavailable","fallback_calls","fallback_failed","fallback_nonzero","fallback_status_unknown","fallback_lines","owners","ambiguous_owners","process_reads","process_failed","expected_missing","enumerations","enumeration_failed","identity_reads","identity_failed","identity_empty","candidates","generic_excluded","claimed_excluded","weak_excluded","conflict_excluded","multiple_candidates","profiles","accepted","retained_uncertain","removed_entries","calls","issueScopes","suppressedScopes"}){
                    object value=receipt[key];if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if((long)row["calls"]<1||(long)row["issueScopes"]>(long)row["calls"]||(long)row["suppressedScopes"]>(long)row["issueScopes"])return;
                object elapsed=receipt["elapsedMs"];if(!(elapsed is double)||Double.IsNaN((double)elapsed)||Double.IsInfinity((double)elapsed)||(double)elapsed<0)return;row["elapsedMs"]=elapsed;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("server_discovery_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Server discovery: role="+role+", outcome="+row["outcome"]+", phase="+row["phase"]+", decision="+row["decision"]+", uncertain="+row["uncertain"]+", TCP/UDP/fallback="+row["tcp"]+"/"+row["udp"]+"/"+row["fallback"]+", fallback exit="+(exit??"unknown")+", native failures/unavailable="+row["native_failed"]+"/"+row["native_unavailable"]+", process/identity failures="+row["process_failed"]+"/"+row["identity_failed"]+", owners/ambiguous/conflicting="+row["owners"]+"/"+row["ambiguous_owners"]+"/"+row["conflict_excluded"]+", accepted/retained uncertain="+row["accepted"]+"/"+row["retained_uncertain"]+", elapsedMs="+elapsed+". Counts describe existing probe observations; empty discovery does not independently verify process-tree exit, identity continuity or gameplay readiness.",false,true);}catch{}
                if(normal)try{ActionLog("Server discovery "+(notice=="later_return"?"later return":"issue summary")+": role="+role+", uncertain="+row["uncertain"]+", TCP/UDP/fallback="+row["tcp"]+"/"+row["udp"]+"/"+row["fallback"]+", failed process/identity reads="+row["process_failed"]+"/"+row["identity_failed"]+", ambiguous/conflicting="+row["ambiguous_owners"]+"/"+row["conflict_excluded"]+", suppressed scopes="+row["suppressedScopes"]+". Uncertainty cannot establish a stopped server; later return is an observer-role observation, not proof of target recovery.",(string)row["outcome"]=="failed");}catch{}
            }catch{}
        }
        public static void ImageResolutionOutcome(IDictionary receipt) {
            if(receipt==null)return;
            try{
                Guid id,observer;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string role=receipt["role"] as string,outcome=receipt["outcome"] as string,result=receipt["result"] as string,notice=receipt["notice"] as string;
                if(Array.IndexOf(new[]{"archive_mc","archive_hy","catalog_mc","catalog_hy","catalog_pz","preview_mc","preview_hy","preview_pz","preview_vehicle","preview_other"},role)<0)return;
                if(outcome!="returned"&&outcome!="failed"&&outcome!="cancelled")return;if(result!="not_assessed"&&result!="map_returned"&&result!="path_returned"&&result!="optional_none")return;
                if(notice!="none"&&notice!="first_issue"&&notice!="summary"&&notice!="later_return")return;if(!(receipt["normalNotice"] is bool))return;
                bool normal=(bool)receipt["normalNotice"];if(normal&&notice!="first_issue"&&notice!="summary")return;
                if(!enabled&&!DebugLoggingEnabled&&!normal)return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"role",role},{"outcome",outcome},{"result",result},{"notice",notice},{"normalNotice",normal},{"sourceCoverageVerified",false},{"previewDecodeVerified",false},{"counterBoundary","observations_not_unique_assets"},{"parentId",CurrentId}};
                foreach(string key in new[]{"json_read","json_ok","json_empty","json_oversized","json_invalid","json_unreadable","manifest_missing","manifest_valid","manifest_schema_missing","manifest_invalid","manifest_unreadable","models","direct","inherited","model_fallback","unresolved","parent_missing","parent_cycle","parent_depth","reference_missing","reference_cycle","reference_depth","optional_absent","lookup_direct","lookup_fallback","lookup_miss","lookup_failed","copy_attempted","copy_returned","copy_failed","retained_fallback","cancelled","calls","issueScopes","suppressedScopes"}){
                    object value=receipt[key];if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if((long)row["calls"]<1||(long)row["issueScopes"]>(long)row["calls"]||(long)row["suppressedScopes"]>(long)row["issueScopes"]||(long)row["copy_returned"]>(long)row["copy_attempted"])return;
                object elapsed=receipt["elapsedMs"];if(!(elapsed is double)||Double.IsNaN((double)elapsed)||Double.IsInfinity((double)elapsed)||(double)elapsed<0)return;row["elapsedMs"]=elapsed;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("image_resolution_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Image resolution: role="+role+", outcome="+outcome+", result="+result+", JSON read/ok/oversized/invalid/unreadable="+row["json_read"]+"/"+row["json_ok"]+"/"+row["json_oversized"]+"/"+row["json_invalid"]+"/"+row["json_unreadable"]+", direct/inherited/unresolved="+row["direct"]+"/"+row["inherited"]+"/"+row["unresolved"]+", parent missing/cycle/depth="+row["parent_missing"]+"/"+row["parent_cycle"]+"/"+row["parent_depth"]+", reference missing/cycle/depth="+row["reference_missing"]+"/"+row["reference_cycle"]+"/"+row["reference_depth"]+", manifest absent/invalid/unreadable="+row["manifest_missing"]+"/"+row["manifest_invalid"]+"/"+row["manifest_unreadable"]+", lookup direct/fallback/miss/failed="+row["lookup_direct"]+"/"+row["lookup_fallback"]+"/"+row["lookup_miss"]+"/"+row["lookup_failed"]+", copy attempted/returned/failed="+row["copy_attempted"]+"/"+row["copy_returned"]+"/"+row["copy_failed"]+", retained fallback="+row["retained_fallback"]+", elapsedMs="+elapsed+". Counts are resolution observations, not unique assets, complete source coverage or decoded preview success; optional absence remains nonfatal and later return is not target recovery.",false,true);}catch{}
                if(normal)try{ActionLog("Image resolution issue summary: role="+role+", outcome="+outcome+", oversized/invalid/unreadable JSON="+row["json_oversized"]+"/"+row["json_invalid"]+"/"+row["json_unreadable"]+", invalid/unreadable manifests="+row["manifest_invalid"]+"/"+row["manifest_unreadable"]+", unresolved="+row["unresolved"]+", failed lookups/copies="+row["lookup_failed"]+"/"+row["copy_failed"]+", suppressed scopes="+row["suppressedScopes"]+". Useful fallback may remain; complete image coverage is unverified.",outcome=="failed");}catch{}
            }catch{}
        }
        public static void PzPackOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id))return;
                object build=receipt["buildId"];Guid buildId;if(build!=null&&(!(build is string)||!Guid.TryParse((string)build,out buildId)))return;
                string outcome=receipt["outcome"] as string,format=receipt["format"] as string;
                if(outcome!="returned"&&outcome!="failed")return;if(format!="unknown"&&format!="modern_unverified"&&format!="v0"&&format!="v1")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"buildId",build},{"outcome",outcome},{"format",format},{"parentId",CurrentId},{"sourceCoverageVerified",false},{"nativeReleaseVerified",false},{"cancellationObservedInsideDecoder",false},{"resultBoundary","extractor_calls_and_using_disposal"}};
                string[] phases={"prepare","open","scan","decode","validate","draw","write","close","complete"};
                foreach(string key in new[]{"phase","failurePhase","finalFailurePhase"}){string value=receipt[key] as string;if(value=="none"){if(key=="phase")return;}else if(Array.IndexOf(phases,value)<0)return;row[key]=value;}
                foreach(string key in new[]{"failure","finalFailure"}){string value=receipt[key] as string;if(value!="none"&&value!="eof"&&value!="invalid_data"&&value!="access"&&value!="io"&&value!="argument"&&value!="other")return;row[key]=value;}
                foreach(string key in new[]{"inputBytes","pagesDeclared","pagesStarted","pagesScanned","pagesCompleted","pagesSkipped","decodeAttempts","decodeReturns","spritesDeclared","spritesParsed","itemsSelected","writeAttempts","writeReturns","returnedWritten","encodedBytesReturned","encodedBytesSkipped","resourcesAcquired","closeAttempts","closeReturns","closeFailures"}){
                    object value=receipt[key];if(value==null){if(key!="inputBytes"&&key!="pagesDeclared"&&key!="returnedWritten")return;row[key]=null;continue;}
                    if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if((long)row["pagesCompleted"]>(long)row["pagesScanned"]||(long)row["pagesScanned"]>(long)row["pagesStarted"]||(long)row["pagesSkipped"]>(long)row["pagesCompleted"]||(row["pagesDeclared"]!=null&&(long)row["pagesStarted"]>(long)row["pagesDeclared"]))return;
                if((long)row["decodeReturns"]>(long)row["decodeAttempts"]||(long)row["decodeAttempts"]>(long)row["pagesScanned"]||(long)row["itemsSelected"]>(long)row["spritesParsed"]||(long)row["spritesParsed"]>(long)row["spritesDeclared"]||(long)row["writeReturns"]>(long)row["writeAttempts"]||(long)row["writeAttempts"]>(long)row["itemsSelected"])return;
                if((long)row["closeAttempts"]>(long)row["resourcesAcquired"]||(long)row["closeReturns"]+(long)row["closeFailures"]!=(long)row["closeAttempts"])return;
                if(outcome=="returned"&&(row["returnedWritten"]==null||(long)row["returnedWritten"]!=(long)row["writeReturns"]||(string)row["phase"]!="complete"||(string)row["failure"]!="none"))return;
                if(outcome=="failed"&&row["returnedWritten"]!=null)return;
                foreach(string key in new[]{"elapsedMs","prepareMs","openMs","scanMs","decodeMs","validateMs","drawMs","writeMs","closeMs"}){object value=receipt[key];if(!(value is double))return;double number=(double)value;if(Double.IsNaN(number)||Double.IsInfinity(number)||number<0)return;row[key]=number;}
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                row["slow"]=(double)row["elapsedMs"]>=1000;
                if(enabled)try{Event("pz_pack_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("PZ pack extraction: outcome="+outcome+", format="+format+", phase="+row["phase"]+", pages started/scanned/completed/skipped="+row["pagesStarted"]+"/"+row["pagesScanned"]+"/"+row["pagesCompleted"]+"/"+row["pagesSkipped"]+", sprites parsed/selected="+row["spritesParsed"]+"/"+row["itemsSelected"]+", decode attempts/returns="+row["decodeAttempts"]+"/"+row["decodeReturns"]+", writes attempted/returned="+row["writeAttempts"]+"/"+row["writeReturns"]+", extractor count="+(row["returnedWritten"]??"unavailable")+", input bytes="+(row["inputBytes"]??"unknown")+", first/final failure="+row["failurePhase"]+"/"+row["finalFailurePhase"]+", close attempts/returns/failures="+row["closeAttempts"]+"/"+row["closeReturns"]+"/"+row["closeFailures"]+", elapsed/scan/decode/draw/write/close ms="+row["elapsedMs"]+"/"+row["scanMs"]+"/"+row["decodeMs"]+"/"+row["drawMs"]+"/"+row["writeMs"]+"/"+row["closeMs"]+", slow="+row["slow"]+". Returned writes and using-disposal calls do not verify native release, durable install or complete source coverage. The decoder does not poll cancellation; this duration does not identify a UI stall cause.",false,true);}catch{}
            }catch{}
        }
        public static void TcpCommandOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id,observer;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string role=receipt["role"] as string;if(role!="rcon"&&role!="telnet")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"role",role},{"parentId",CurrentId},
                    {"resultBoundary","existing_adapter_contract"},{"episodeScope","observer_role_aggregate"},{"responseCompleteVerified",false},{"gameAcknowledged",false},{"hardDeadlineGuaranteed",false},{"readLineDelimiterObserved",false},{"resourceReleaseVerified",false},{"byteCountBoundary","returned_readbytes_arrays_only"}};
                var phases=new[]{"prepare","connect","auth_write","auth_read","command_write","response_read","initial_write","prompt_read","exit_write","complete"};
                var ends=new[]{"not_attempted","auth_response","pattern","deadline","eof","prompt","short_body_heuristic","eof_after_output","eof_before_output","read_error"};
                var allowed=new Dictionary<string,string[]>{
                    {"phase",phases},{"connect",new[]{"not_attempted","attempted","returned","unconfirmed","threw"}},
                    {"auth",new[]{"not_attempted","attempted","refused","response_shape_accepted","success_pattern_observed","unconfirmed"}},
                    {"command",new[]{"not_attempted","attempted","write_returned","threw"}},
                    {"promptEnd",ends},{"authEnd",ends},{"responseEnd",ends},
                    {"failure",new[]{"none","eof","timeout","io","cancelled","access","other"}},
                    {"readFailure",new[]{"none","eof","timeout","io","cancelled","access","other","short_header","invalid_size","incomplete_packet"}},
                    {"initialWrite",new[]{"not_attempted","attempted","returned","threw"}},{"exitWrite",new[]{"not_attempted","attempted","returned","threw"}},
                    {"outcome",new[]{"interrupted","adapter_returned","failed"}},{"transition",new[]{"none","first_issue","summary","later_boundary_observed"}},
                    {"publication",new[]{"not_requested","contended","returned","failed"}}
                };
                foreach(var item in allowed){string value=receipt[item.Key] as string;if(value==null||Array.IndexOf(item.Value,value)<0)return;row[item.Key]=value;}
                string failurePhase=receipt["failurePhase"] as string;if(failurePhase!="none"&&Array.IndexOf(phases,failurePhase)<0)return;row["failurePhase"]=failurePhase;
                if(!(receipt["legacySuccess"] is bool))return;row["legacySuccess"]=receipt["legacySuccess"];
                foreach(string key in new[]{"authFrames","responseFrames","otherFrames","invalidFrames","bytesRead","promptLines","authLines","responseLines","responseCharacters","returnedCharacters","elapsedMs","calls","issueAttempts","suppressedAttempts"}){
                    object value=receipt[key];if(value==null){if(key!="bytesRead"||role!="telnet")return;row[key]=null;continue;}
                    if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if((long)row["calls"]<1||(long)row["issueAttempts"]>(long)row["calls"]||(long)row["suppressedAttempts"]>(long)row["issueAttempts"])return;
                if(role=="rcon"&&((string)row["promptEnd"]!="not_attempted"||(long)row["responseLines"]!=0||(string)row["auth"]=="success_pattern_observed"))return;
                if(role=="telnet"&&((long)row["authFrames"]!=0||(long)row["responseFrames"]!=0||(string)row["auth"]=="response_shape_accepted"))return;
                if((bool)row["legacySuccess"]!=((string)row["outcome"]=="adapter_returned"))return;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("tcp_command_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("TCP command: role="+role+", connect="+row["connect"]+", auth="+row["auth"]+", command="+row["command"]+", prompt/auth/response end="+row["promptEnd"]+"/"+row["authEnd"]+"/"+row["responseEnd"]+", read failure="+row["readFailure"]+", response frames/lines/observed characters/returned characters="+row["responseFrames"]+"/"+row["responseLines"]+"/"+row["responseCharacters"]+"/"+row["returnedCharacters"]+", invalid frames="+row["invalidFrames"]+", legacy result="+row["legacySuccess"]+", phase="+row["phase"]+", failure phase="+failurePhase+", elapsedMs="+row["elapsedMs"]+". These are existing adapter/response-boundary observations, not verified full output or game acknowledgement. Short-body/EOF heuristics do not prove completeness; polling does not guarantee a hard blocking-read deadline and ReadLine does not expose its delimiter. Close attempts do not verify native release.",false,true);}catch{}
            }catch{}
        }
        public static void ReadinessEvidence(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id,observer;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string[] sources={"api_response","api_roster","port_listener","unavailable","game_signal","reported_players"};
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"parentId",CurrentId},{"gameplayJoinabilityVerified",false},{"listenerIdentityRevalidated",false},{"authenticationRequiredVerified",false},{"connectionTestPerformed",false},{"strongestBoundary","historical_observation_in_published_session"}};
                var allowed=new Dictionary<string,string[]>{
                    {"source",sources},{"strongest",sources},
                    {"policy",new[]{"no_promotion","rest_response","listener_fallback","existing_caller"}},
                    {"stateSchema",new[]{"not_requested","not_returned","invalid_text","parse_failed","object_unvalidated","array_unvalidated","unrecognized"}},
                    {"playersSchema",new[]{"not_returned","invalid_text","parse_failed","object_unvalidated","roster_array","unrecognized"}},
                    {"stateAuth",new[]{"not_attempted","refused","response_with_credentials","response_without_credentials","unconfirmed"}},
                    {"playersAuth",new[]{"not_attempted","refused","response_with_credentials","response_without_credentials","unconfirmed"}},
                    {"listener",new[]{"not_queried","none","published_pid_match","unknown_owner","unrelated_pid","mixed_owners","invalid_config","query_failed"}},
                    {"transition",new[]{"none","first_observation","evidence_changed","summary"}}
                };
                foreach(var item in allowed){string value=receipt[item.Key] as string;if(value==null||Array.IndexOf(item.Value,value)<0)return;row[item.Key]=value;}
                foreach(string key in new[]{"listenerCount","matchingPublishedPids","unknownOwnerPids","reportedPlayers","calls","changes","suppressed","elapsedMs","stateStatus","playersStatus"}){
                    object value=receipt[key];if(value==null){if(key!="reportedPlayers"&&key!="stateStatus"&&key!="playersStatus")return;row[key]=null;continue;}
                    if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;
                    if((key=="stateStatus"||key=="playersStatus")&&(number<100||number>599))return;row[key]=number;
                }
                if((long)row["calls"]<1||(long)row["matchingPublishedPids"]+(long)row["unknownOwnerPids"]>(long)row["listenerCount"]||(long)row["changes"]>(long)row["calls"]||(long)row["suppressed"]>(long)row["calls"])return;
                foreach(string key in new[]{"observedUtc","strongestObservedUtc"}){DateTime utc;if(!(receipt[key] is string)||!DateTime.TryParseExact((string)receipt[key],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row[key]=receipt[key];}
                if(enabled)try{Event("readiness_evidence",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Readiness evidence: source="+row["source"]+", strongest previously observed="+row["strongest"]+", policy="+row["policy"]+", API state/players shape="+row["stateSchema"]+"/"+row["playersSchema"]+", auth observation="+row["stateAuth"]+"/"+row["playersAuth"]+", HTTP="+(row["stateStatus"]??"unknown")+"/"+(row["playersStatus"]??"unknown")+", listener="+row["listener"]+", listeners/published PID matches/unknown owners="+row["listenerCount"]+"/"+row["matchingPublishedPids"]+"/"+row["unknownOwnerPids"]+", roster count="+(row["reportedPlayers"]??"unknown")+", transition="+row["transition"]+", elapsedMs="+row["elapsedMs"]+". Object parsing is not vendor-state validation; credentials sent do not prove authentication was required; a published PID match is not revalidated process identity. Historical stronger evidence is not current connection proof; gameplay joinability has not been tested.",false,true);}catch{}
            }catch{}
        }
        public static void NativeControlOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id,observer;
                if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id)||!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string role=receipt["role"] as string;
                if(role!="stdin"&&role!="console_signal"&&role!="console_visibility"&&role!="borderless_resize")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"role",role},{"parentId",CurrentId},
                    {"resultBoundary","existing_calls_and_published_ownership"},{"episodeScope","observer_role_aggregate"},{"foregroundObserved",false},{"gameAcknowledged",false},{"nativeEffectVerified",false},{"nativeError","not_captured_by_declaration"}};
                var allowed=new Dictionary<string,string[]>{
                    {"phase",new[]{"prepare","selection","stream_write","stream_flush","restore","focus","focus_wait","payload","enter","signal_setup","signal","stop_wait","force_fallback","stop_finalize","visibility","release","message","complete"}},
                    {"outcome",new[]{"not_attempted","returned","failed","refused","threw"}},
                    {"selection",new[]{"not_assessed","owned_stream","expected_instance_refused","no_process_name","name_first","title_first","no_window","window_lost","no_process","identity_changed","captured_identity","console_handle","form_handle"}},
                    {"identity",new[]{"unverified","published_stream","creation_checked"}},
                    {"visibility",new[]{"not_called","attempted","previously_visible","previously_hidden","threw_no_return"}},
                    {"focus",new[]{"not_called","attempted","returned_true","returned_false","threw_no_return"}},
                    {"payload",new[]{"not_called","attempted","returned","threw"}},
                    {"enter",new[]{"not_called","attempted","returned","threw"}},
                    {"signal",new[]{"not_called","attempted","returned_true","returned_false","threw"}},
                    {"release",new[]{"not_called","attempted","returned_true","returned_false","threw_no_return"}},
                    {"message",new[]{"not_called","attempted","returned_uninterpreted","threw"}},
                    {"stream",new[]{"not_called","attempted","returned","threw","busy"}},
                    {"fallback",new[]{"none","stream_failed"}},
                    {"stop",new[]{"not_requested","not_attempted","interrupted","adapter_returned"}},
                    {"ownership",new[]{"not_assessed","present","absent","unknown"}},
                    {"transition",new[]{"none","first_issue","summary","later_call_returned"}},
                    {"publication",new[]{"not_requested","contended","returned","failed"}}
                };
                foreach(var item in allowed){string value=receipt[item.Key] as string;if(value==null||Array.IndexOf(item.Value,value)<0)return;row[item.Key]=value;}
                string failurePhase=receipt["failurePhase"] as string;
                if(failurePhase!="none"&&Array.IndexOf(allowed["phase"],failurePhase)<0)return;row["failurePhase"]=failurePhase;
                foreach(string key in new[]{"candidates","elapsedMs","calls","issueAttempts","suppressedAttempts"}){object value=receipt[key];if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;}
                if((long)row["calls"]<1||(long)row["issueAttempts"]>(long)row["calls"]||(long)row["suppressedAttempts"]>(long)row["issueAttempts"])return;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(role!="stdin"&&((string)row["payload"]!="not_called"||(string)row["enter"]!="not_called"||(string)row["focus"]!="not_called"||(string)row["stream"]!="not_called"))return;
                if(role!="console_signal"&&((string)row["signal"]!="not_called"||(string)row["stop"]!="not_requested"||(string)row["ownership"]!="not_assessed"))return;
                if(role!="borderless_resize"&&((string)row["release"]!="not_called"||(string)row["message"]!="not_called"))return;
                if((string)row["identity"]=="creation_checked"){
                    string selection=(string)row["selection"];
                    bool signalTarget=role=="console_signal"&&selection=="captured_identity";
                    bool windowTarget=role=="stdin"&&(long)row["candidates"]>0&&(string)row["stream"]=="not_called"&&
                        (selection=="captured_identity"||selection=="expected_instance_refused"||selection=="window_lost");
                    if(!signalTarget&&!windowTarget)return;
                }
                if(enabled)try{Event("native_control_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Native control: role="+role+", selection="+row["selection"]+", candidates="+row["candidates"]+", identity="+row["identity"]+", prior visibility="+row["visibility"]+", focus="+row["focus"]+", payload/enter calls="+row["payload"]+"/"+row["enter"]+", stream="+row["stream"]+", signal="+row["signal"]+", release/message="+row["release"]+"/"+row["message"]+", stop adapter="+row["stop"]+", published owner="+row["ownership"]+", outcome="+row["outcome"]+", phase="+row["phase"]+", failure phase="+failurePhase+", elapsedMs="+row["elapsedMs"]+". API return and adapter completion are separate evidence; foreground destination, game acknowledgement, save and GUI effect remain unverified. ShowWindow is previous visibility; SendMessage return is uninterpreted; no native last-error was captured.",false,true);}catch{}
            }catch{}
        }
        public static void LifecycleOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id))return;
                Guid origin;object originValue=receipt["originId"];
                if(originValue!=null&&(!(originValue is string)||!Guid.TryParse((string)originValue,out origin)))return;
                string trigger=receipt["trigger"] as string,stop=receipt["stopCall"] as string,state=receipt["stopState"] as string,outcome=receipt["outcome"] as string,recovery=receipt["recovery"] as string,launch=receipt["launch"] as string,pub=receipt["runtimePublication"] as string;
                switch(trigger){case "startup_failure":case "idle_7dtd_signal":case "idle_first_player":case "idle_after_leave":case "recovery":break;default:return;}
                switch(stop){case "not_attempted":case "returned_true":case "returned_false":case "returned_unknown":case "threw":break;default:return;}
                if(state!="not_assessed"&&state!="unconfirmed"&&state!="adapter_completed_ownership_clear")return;
                if(outcome!="interrupted"&&outcome!="handled_completed"&&outcome!="handled_unconfirmed"&&outcome!="startup_handled"&&outcome!="recovery_handled")return;
                switch(recovery){case "not_assessed":case "disabled":case "budget_exhausted":case "queued":case "queued_publication_unconfirmed":case "not_observed":case "ownership_blocked":case "start_returned":case "retry_queued":break;default:return;}
                switch(launch){case "not_attempted":case "attempted":case "threw":case "reported_started":case "reported_failed":case "already_running":case "unknown_return":break;default:return;}
                if(pub!="not_attempted"&&pub!="attempted"&&pub!="returned")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"originId",originValue},{"trigger",trigger},{"stopCall",stop},{"stopState",state},{"outcome",outcome},{"recovery",recovery},{"launch",launch},{"runtimePublication",pub},
                    {"ownershipBoundary","published_tables_only"},{"independentNativeExitVerified",false},{"saveVerified",false},{"parentId",CurrentId}};
                foreach(string key in new[]{"phase","failurePhase","finalFailurePhase"}){
                    string phase=receipt[key] as string;
                    switch(phase){case "prepare":case "stop_call":case "runtime_publish":case "rule_clear":case "notification":case "budget":case "recovery_admission":case "ownership_gate":case "restart_call":case "recovery_cleanup":case "retry_admission":break;case "none":if(key=="phase")return;break;default:return;}row[key]=phase;
                }
                foreach(string key in new[]{"failure","finalFailure"}){string failure=receipt[key] as string;switch(failure){case "none":case "io":case "access":case "cancelled":case "transport":case "timeout":case "other":break;default:return;}row[key]=failure;}
                foreach(string key in new[]{"beforeKnown","afterKnown","ruleCleared"}){if(!(receipt[key] is bool))return;row[key]=receipt[key];}
                foreach(string key in new[]{"beforeTracked","afterTracked"}){string tracked=receipt[key] as string;if(tracked!="present"&&tracked!="absent"&&tracked!="unknown")return;row[key]=tracked;}
                foreach(string key in new[]{"beforeRetained","afterRetained","attempt","maximum","elapsedMs"}){
                    object value=receipt[key];if(value==null){if(key!="afterRetained"&&key!="attempt"&&key!="maximum")return;row[key]=null;continue;}
                    if(!(value is int)&&!(value is long))return;long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if(state=="adapter_completed_ownership_clear"&&(stop!="returned_true"||!(bool)row["afterKnown"]||!Object.Equals(row["afterRetained"],0L)||(string)row["afterTracked"]!="absent"))return;
                if(outcome=="handled_completed"&&(state!="adapter_completed_ownership_clear"||!(bool)row["ruleCleared"]||pub!="returned"))return;
                if(outcome=="handled_unconfirmed"&&(state!="unconfirmed"||(bool)row["ruleCleared"]))return;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("lifecycle_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Lifecycle consumer: trigger="+trigger+", stop call="+stop+", stop evidence="+state+", registered owner observations before/after="+row["beforeRetained"]+"/"+(row["afterRetained"]??"unknown")+", outcome="+outcome+", recovery="+recovery+", launch call="+launch+", runtime publication="+pub+", original phase="+row["failurePhase"]+", final phase="+row["finalFailurePhase"]+", elapsedMs="+row["elapsedMs"]+". Published ownership and adapter return are separate observations; an exception does not establish still running or completed teardown. Handling an idle rule or queueing recovery is not completed shutdown, game save or replacement launch.",false,true);}catch{}
            }catch{}
        }
        public static void ApiRequestOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id))return;
                string role=receipt["role"] as string,outcome=receipt["outcome"] as string;
                if(role!="palworld"&&role!="satisfactory"&&role!="rest_command"&&role!="api_command")return;
                if(outcome!="returned"&&outcome!="failed"&&outcome!="threw"&&outcome!="refused"&&outcome!="prepared"&&outcome!="alternate_route")return;
                Guid observer;if(!(receipt["observerId"] is string)||!Guid.TryParse((string)receipt["observerId"],out observer))return;
                string publication=receipt["publication"] as string;if(publication!="not_requested"&&publication!="contended"&&publication!="returned")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"observerId",observer.ToString("N")},{"sharedSnapshotPublication",publication},{"role",role},{"outcome",outcome},{"resultBoundary","existing_helper_or_preparation_contract"},{"episodeScope","observer_role_aggregate"},{"targetRecovery","not_assessed"},{"gameActionVerified",false},{"parentId",CurrentId}};
                foreach(string key in new[]{"requested","effective"}){
                    string method=receipt[key] as string;switch(method){case "GET":case "POST":case "PUT":case "PATCH":case "DELETE":case "HEAD":case "OPTIONS":case "other":break;case "unknown":if(key=="requested")return;break;default:return;}row[key]=method;
                }
                foreach(string key in new[]{"phase","failurePhase"}){
                    string phase=receipt[key] as string;switch(phase){case "prepare":case "setup":case "serialize":case "write":case "transport":case "read":case "resource_close":case "parse":case "schema":case "policy_restore":case "complete":break;case "none":if(key=="phase")return;break;default:return;}row[key]=phase;
                }
                string preparation=receipt["preparation"] as string,response=receipt["response"] as string,schema=receipt["schema"] as string,kind=receipt["functionKind"] as string,transport=receipt["transport"] as string,failure=receipt["failure"] as string,fallback=receipt["fallback"] as string,transition=receipt["transition"] as string;
                switch(preparation){case "none":case "no_body":case "default_body":case "raw_text":case "serialized":case "serialization_fallback":case "serialization_failed":case "json_input":case "raw_fallback":case "null_fallback":case "named_argument":case "ignored_argument":case "default_argument":case "default_after_parse_failure":case "default_after_ignored_argument":break;default:return;}
                switch(response){case "not_observed":case "unavailable":case "empty":case "json":case "null_json":case "malformed":case "cmdlet_value":break;default:return;}
                if(schema!="not_assessed"&&schema!="validated"&&schema!="rejected"||kind!="state_query"&&kind!="other")return;
                if(transport!="not_attempted"&&transport!="attempted"&&transport!="returned"&&transport!="failed")return;
                switch(failure){case "none":case "io":case "access":case "transport":case "timeout":case "cancelled":case "other":break;default:return;}
                if(fallback!="none"&&fallback!="bounded_alternate")return;
                if(transition!="none"&&transition!="first_issue"&&transition!="summary"&&transition!="later_usable_attempt")return;
                row["preparation"]=preparation;row["response"]=response;row["schema"]=schema;row["functionKind"]=kind;row["transport"]=transport;row["failure"]=failure;row["fallback"]=fallback;row["transition"]=transition;
                row["emptyBodyPolicy"]=role=="satisfactory"?(kind=="state_query"?"required_state_schema":"allowed_by_existing_helper"):"not_assessed";
                object status=receipt["status"];if(status!=null){if(!(status is int)&&!(status is long))return;long number=Convert.ToInt64(status);if(number<100||number>599)return;row["status"]=number;}else row["status"]=null;
                foreach(string key in new[]{"attempt","elapsedMs","calls","issueAttempts","suppressedAttempts"}){object value=receipt[key];if(!(value is int)&&!(value is long))return;long count=Convert.ToInt64(value);if(count<0)return;row[key]=count;}
                if((long)row["attempt"]<1||(long)row["attempt"]>2||(long)row["calls"]==0||(long)row["issueAttempts"]>(long)row["calls"]||(long)row["suppressedAttempts"]>(long)row["issueAttempts"])return;
                if(schema=="validated"&&(role!="satisfactory"||kind!="state_query"||response!="json"||transport!="returned"))return;
                if(outcome=="alternate_route"&&(role!="palworld"||!Object.Equals(row["status"],404L)||fallback!="bounded_alternate"))return;
                if((role=="rest_command"||role=="api_command")&&(transport!="not_attempted"||response!="not_observed"||schema!="not_assessed"))return;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("api_request_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("API attempt: role="+role+", attempt="+row["attempt"]+", requested/effective="+row["requested"]+"/"+row["effective"]+", preparation="+preparation+", transport="+transport+", HTTP="+(row["status"]??"unknown")+", response="+response+", schema="+schema+", outcome="+outcome+", last/first failure phase="+row["phase"]+"/"+row["failurePhase"]+", elapsedMs="+row["elapsedMs"]+". Existing return contracts are preserved; HTTP or helper success is not verified game action. Cmdlet-return parsing/serialization is not a completeness guarantee. Role-level later return does not prove the earlier target recovered.",false,true);}catch{}
            }catch{}
        }
        public static void HttpResourceOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid id;if(!(receipt["id"] is string)||!Guid.TryParse((string)receipt["id"],out id))return;
                string role=receipt["role"] as string,transition=receipt["transition"] as string;
                switch(role){case "discord_api":case "discord_webhook":case "launcher_exit":case "launcher_fallback":case "palworld_error":case "satisfactory_api":case "server_http":break;default:return;}
                if(transition!="failure"&&transition!="summary"&&transition!="close_calls_returned")return;
                var row=new Dictionary<string,object>{{"id",id.ToString("N")},{"role",role},{"transition",transition},{"releaseBoundary","direct_close_call_return"},{"physicalReleaseVerified",false},{"deliveryVerified",false},{"parentId",CurrentId}};
                foreach(string key in new[]{"primary","inspection"}){
                    string kind=receipt[key] as string;switch(kind){case "none":case "io":case "access":case "transport":case "timeout":case "cancelled":case "other":break;default:return;}row[key]=kind;
                }
                long acquired=0,returned=0,unconfirmed=0;
                foreach(string name in new[]{"requestStream","response","responseStream","reader","errorResponse","errorStream","errorReader"}){
                    string state=receipt[name+"State"] as string,kind=receipt[name+"Failure"] as string;
                    if(state!="not_acquired"&&state!="returned"&&state!="failed")return;
                    switch(kind){case "none":case "io":case "access":case "transport":case "timeout":case "cancelled":case "other":break;default:return;}
                    if((state=="failed")== (kind=="none"))return;
                    if(state!="not_acquired")acquired++;if(state=="returned")returned++;if(state=="failed")unconfirmed++;
                    row[name+"State"]=state;row[name+"Failure"]=kind;
                }
                foreach(string key in new[]{"acquired","returned","unconfirmed","elapsedMs","calls","cleanupIssueScopes","suppressedScopes"}){
                    object value=receipt[key];if(!(value is int)&&!(value is long))return;long count=Convert.ToInt64(value);if(count<0)return;row[key]=count;
                }
                if((long)row["acquired"]!=acquired||(long)row["returned"]!=returned||(long)row["unconfirmed"]!=unconfirmed||(long)row["calls"]==0||(long)row["cleanupIssueScopes"]>(long)row["calls"]||(long)row["suppressedScopes"]>(long)row["cleanupIssueScopes"])return;
                bool issue=unconfirmed>0||(string)row["inspection"]!="none";
                if(transition=="close_calls_returned"?(issue||acquired==0):!issue)return;
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;row["observedUtc"]=receipt["observedUtc"];
                if(enabled)try{Event("http_resource_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("HTTP acquired resources: role="+role+", transition="+transition+", original="+row["primary"]+", inspection="+row["inspection"]+", acquired/close-returned/unconfirmed="+acquired+"/"+returned+"/"+unconfirmed+", elapsedMs="+row["elapsedMs"]+", suppressed scopes="+row["suppressedScopes"]+". Original and cleanup outcomes stay separate. Each resource gets one direct close attempt; returned calls do not verify physical release, connection reuse or remote delivery.",false,true);}catch{}
            }catch{}
        }
        public static void DiscordQueueOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid session;if(!(receipt["session"] is string)||!Guid.TryParse((string)receipt["session"],out session))return;
                string queue=receipt["queue"] as string,phase=receipt["phase"] as string,outcome=receipt["outcome"] as string,transition=receipt["transition"] as string;
                if(queue!="webhook"&&queue!="outbox")return;
                if(phase!="active"&&phase!="shutdown_drain"&&phase!="listener_terminal")return;
                if(outcome!="completed"&&outcome!="interrupted"&&outcome!="in_progress"&&outcome!="not_drained"&&outcome!="unavailable")return;
                if(transition!="none"&&transition!="first_issue"&&transition!="summary"&&transition!="qualified_return")return;
                if(!(receipt["queueAvailable"] is bool))return;bool available=(bool)receipt["queueAvailable"];
                if((outcome=="unavailable")==available||outcome=="not_drained"&&phase!="listener_terminal"||phase=="listener_terminal"&&outcome!="not_drained"&&outcome!="unavailable")return;
                object pending=receipt["remaining"];long? remaining=null;
                if(pending!=null){if(!available||(!(pending is long)&&!(pending is int)))return;remaining=Convert.ToInt64(pending);if(remaining<0)return;}
                DateTime utc;if(!(receipt["observedUtc"] is string)||!DateTime.TryParseExact((string)receipt["observedUtc"],"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out utc)||utc.Kind!=DateTimeKind.Utc)return;
                var row=new Dictionary<string,object>{{"session",session.ToString("N")},{"queue",queue},{"phase",phase},{"outcome",outcome},{"transition",transition},
                    {"queueAvailable",available},{"remaining",remaining},{"observedUtc",receipt["observedUtc"]},{"dequeueBoundary","successful_try_dequeue_return"},
                    {"confirmationBoundary","sender_reported_request_success"},{"dequeuedPolicy","not_requeued"},{"remainingPolicy","still_queued_at_observation"},{"remoteVisibility","unknown"},{"deliveryVerified",false},{"parentId",CurrentId}};
                foreach(string key in new[]{"passes","suppressedObservations","elapsedMs"}){
                    object value=receipt[key];if(!(value is int)&&!(value is long))return;long count=Convert.ToInt64(value);if(count<0)return;row[key]=count;
                }
                foreach(string key in new[]{"Dequeued","Confirmed","ConfirmedBot","ConfirmedWebhook","ConfirmedFallback","Failed","Unconfigured","Blank","Uncertain","Exceptions"}){
                    foreach(string prefix in new[]{"pass","total"}){object value=receipt[prefix+key];if(!(value is int)&&!(value is long))return;long count=Convert.ToInt64(value);if(count<0)return;row[prefix+key]=count;}
                    if((long)row["pass"+key]>(long)row["total"+key])return;
                }
                foreach(string prefix in new[]{"pass","total"}){
                    if((long)row[prefix+"Dequeued"]!=(long)row[prefix+"Confirmed"]+(long)row[prefix+"Failed"]+(long)row[prefix+"Unconfigured"]+(long)row[prefix+"Blank"]+(long)row[prefix+"Uncertain"])return;
                    if((long)row[prefix+"Confirmed"]!=(long)row[prefix+"ConfirmedBot"]+(long)row[prefix+"ConfirmedWebhook"]||(long)row[prefix+"ConfirmedFallback"]>(long)row[prefix+"ConfirmedWebhook"])return;
                }
                if((long)row["passes"]==0||queue=="outbox"&&(long)row["totalConfirmedWebhook"]!=0)return;
                if((outcome=="not_drained"||outcome=="unavailable")&&(long)row["passDequeued"]!=0)return;
                if((transition=="first_issue"||transition=="summary")&&(long)row["passFailed"]+(long)row["passUnconfigured"]+(long)row["passUncertain"]+(long)row["passExceptions"]==0)return;
                if(transition=="qualified_return"&&((long)row["passConfirmed"]==0||(long)row["passFailed"]+(long)row["passUnconfigured"]+(long)row["passUncertain"]+(long)row["passExceptions"]!=0))return;
                if(enabled)try{Event("discord_queue_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Discord outbound queue: kind="+queue+", phase="+phase+", pass="+outcome+", transition="+transition+", observed dequeued/sender-confirmed/failed/unconfigured/blank/uncertain="+row["passDequeued"]+"/"+row["passConfirmed"]+"/"+row["passFailed"]+"/"+row["passUnconfigured"]+"/"+row["passBlank"]+"/"+row["passUncertain"]+", remaining="+(row["remaining"]??"unknown")+", elapsedMs="+row["elapsedMs"]+" including send/rate waits. Counts are call-boundary observations; no dequeue is replayed. Remaining is a concurrent queue snapshot, not closed-source coverage, and sender confirmation does not verify remote visibility or delivery.",false,true);}catch{}
            }catch{}
        }
        public static void DiscordPollHealth(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try{
                Guid session;if(!(receipt["session"] is string)||!Guid.TryParse((string)receipt["session"],out session))return;
                string loop=receipt["loop"] as string,overall=receipt["overall"] as string,phase=receipt["phase"] as string,transition=receipt["transition"] as string;
                switch(loop){case "initializing":case "polling":case "stopped":case "failed":case "unconfigured":break;default:return;}
                if(overall!="unknown"&&overall!="healthy"&&overall!="degraded")return;
                if(phase!="loop"&&phase!="identity"&&phase!="bootstrap"&&phase!="poll"&&phase!="handler")return;
                if(phase=="loop"){if(transition!=loop)return;}else if(transition!="failure"&&transition!="summary"&&transition!="recovery"&&transition!="observed")return;
                var row=new Dictionary<string,object>{{"session",session.ToString("N")},{"loop",loop},{"overall",overall},{"phase",phase},{"transition",transition},
                    {"evidenceBoundary","last_observed_requests_and_handler_calls"},{"commandDeliveryVerified",false},{"parentId",CurrentId}};
                foreach(string name in new[]{"identity","bootstrap","poll","handler"}){
                    string outcome=receipt[name] as string;
                    bool failure=outcome=="timeout"||outcome=="transport_failure"||outcome=="http_failure"||outcome=="parse_failure"||outcome=="handler_failure";
                    bool success=name=="identity"?outcome=="identity_known":name=="handler"?outcome=="handler_returned":outcome=="empty"||outcome=="messages";
                    if(outcome!="unknown"&&!failure&&!success)return;
                    if(name=="handler"&&failure&&outcome!="handler_failure"||name!="handler"&&outcome=="handler_failure")return;
                    row[name]=outcome;
                    foreach(string key in new[]{"Attempts","Failures","Consecutive","Suppressed"}){
                        object value=receipt[name+key];if(!(value is int)&&!(value is long))return;
                        long count=Convert.ToInt64(value);if(count<0)return;row[name+key]=count;
                    }
                    if((long)row[name+"Failures"]>(long)row[name+"Attempts"]||(long)row[name+"Consecutive"]>(long)row[name+"Failures"]||(long)row[name+"Suppressed"]>(long)row[name+"Failures"])return;
                    foreach(string key in new[]{"StatusCode","Messages"}){
                        object value=receipt[name+key];if(value==null){row[name+key]=null;continue;}
                        if(!(value is int)&&!(value is long))return;
                        long number=Convert.ToInt64(value);if(key=="StatusCode"?(number<100||number>599):number<0)return;row[name+key]=number;
                    }
                    object utc=receipt[name+"ObservedUtc"];DateTime stamp;
                    if(utc!=null&&(!(utc is string)||!DateTime.TryParseExact((string)utc,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out stamp)||stamp.Kind!=DateTimeKind.Utc))return;
                    row[name+"ObservedUtc"]=utc;
                    if(outcome=="empty"&&!Object.Equals(row[name+"Messages"],0L)||outcome=="messages"&&(row[name+"Messages"]==null||(long)row[name+"Messages"]==0))return;
                }
                string identity=(string)row["identity"],bootstrap=(string)row["bootstrap"],poll=(string)row["poll"];
                bool prerequisiteFailure=identity!="unknown"&&identity!="identity_known"||bootstrap!="unknown"&&bootstrap!="empty"&&bootstrap!="messages";
                string expectedOverall=loop=="failed"||loop=="unconfigured"||prerequisiteFailure||(long)row["pollConsecutive"]>0||(long)row["handlerConsecutive"]>0?"degraded":
                    identity=="identity_known"&&(bootstrap=="empty"||bootstrap=="messages")&&(poll=="empty"||poll=="messages")?"healthy":"unknown";
                if(overall!=expectedOverall)return;
                if(enabled)try{Event("discord_poll_health",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("Discord listener: loop="+loop+", observed health="+overall+", phase="+phase+", transition="+transition+", identity="+row["identity"]+", bootstrap="+row["bootstrap"]+", poll="+row["poll"]+", handler="+row["handler"]+", poll attempts/failures/suppressed="+row["pollAttempts"]+"/"+row["pollFailures"]+"/"+row["pollSuppressed"]+". This is last-observed health; a running loop or request return does not verify command delivery or current connectivity.",false,true);}catch{}
            }catch{}
        }
        public static void PzQueryOutcome(IDictionary receipt) {
            if((!enabled&&!DebugLoggingEnabled)||receipt==null)return;
            try {
                string boundary=receipt["boundary"] as string,stage=receipt["stage"] as string,reason=receipt["reason"] as string,failure=receipt["failureKind"] as string;
                if(boundary!="observed"&&boundary!="failed"&&boundary!="cancelled")return;
                string expected;
                switch(reason){
                    case "armed":expected="Armed";break;case "waiting":expected="Waiting";break;case "observed":expected="Observed";break;
                    case "cancelled":expected="Cancelled";break;case "construction_failed":expected="Unavailable";break;
                    case "process_changed":case "clock_backwards":case "timeout":case "send_failed":case "wall_clock_before":case "wall_clock_after":case "file_changed":case "byte_budget":case "read_failed":expected="Failed";break;
                    default:return;
                }
                if(stage!=expected||(boundary=="observed")!=(stage=="Observed"))return;
                switch(failure){case "none":case "unknown":case "invalid_data":case "access":case "encoding":case "identity":case "regex_timeout":case "io":break;default:return;}
                if((reason=="construction_failed")!=(failure=="unknown"))return;
                if(reason=="read_failed"?(failure=="none"):(failure!="none"&&failure!="unknown"))return;
                bool unavailable=stage=="Unavailable";
                var row=new Dictionary<string,object>{{"boundary",boundary},{"stage",stage},{"reason",reason},{"failureKind",failure},
                    {"wireResponseVerified",false},{"lifecycleCompletion","not_assessed"},{"elapsedBoundary","last_valid_monotonic_check"},{"remainingBoundary","last_successful_read"},{"parentId",CurrentId}};
                foreach(string key in new[]{"bytesRead","rejectedHeaders","lastCheckedElapsedMilliseconds","polls","readVisits","readCompleted","linesRead","linesExamined","candidateHeaders","malformedHeaders","invalidTimeHeaders","ambiguousTimeHeaders","staleHeaders","futureHeaders","visitFailures","recoveredEncodingBytes","remainingBytes","bufferedCharacters","count"}){
                    object value=receipt[key];
                    if(value==null){if(!unavailable&&key!="remainingBytes"&&key!="bufferedCharacters"&&key!="count")return;row[key]=null;continue;}
                    if(unavailable||(!(value is int)&&!(value is long)))return;
                    long number=Convert.ToInt64(value);if(number<0)return;row[key]=number;
                }
                if((stage=="Observed")!=(row["count"]!=null))return;
                if(!unavailable){
                    long rejected=(long)row["rejectedHeaders"];
                    if(rejected!=(long)row["malformedHeaders"]+(long)row["invalidTimeHeaders"]+(long)row["ambiguousTimeHeaders"]+(long)row["staleHeaders"]+(long)row["futureHeaders"])return;
                    if((long)row["linesExamined"]>(long)row["linesRead"]||(long)row["candidateHeaders"]>(long)row["linesExamined"]||rejected>(long)row["candidateHeaders"]||(long)row["readCompleted"]>(long)row["readVisits"]||(long)row["readVisits"]>(long)row["polls"])return;
                }
                if(enabled)try{Event("pz_query_outcome",row);}catch{}
                if(DebugLoggingEnabled)try{ActionLog("PZ fresh player query: boundary="+boundary+", stage="+stage+", reason="+reason+", failure="+failure+", count="+(row["count"]??"unknown")+", rejected headers="+(row["rejectedHeaders"]??"unknown")+", bytes read="+(row["bytesRead"]??"unknown")+", last checked elapsed ms="+(row["lastCheckedElapsedMilliseconds"]??"unknown")+". Header observation is not wire response proof or lifecycle completion. Read counters exclude initial anchoring; unread bytes describe only the latest successful read and exclude buffered lines.",false,true);}catch{}
            } catch {}
        }
        public static void HytaleCaptureHealth(IDictionary receipt) {
            if(!enabled||receipt==null)return;
            try{
                string outcome=receipt["outcome"] as string,coverage=receipt["coverage"] as string;
                if(outcome!="completed"&&outcome!="failed"&&outcome!="cancelled"&&outcome!="timeout")return;
                if(coverage!="partial"&&coverage!="unknown"&&coverage!="observed_complete")return;
                Guid id;if(!(receipt["captureId"] is string)||!Guid.TryParse((string)receipt["captureId"],out id))return;
                foreach(string key in new[]{"authenticationCapture","textCaptureRequested","stdoutEnded","stderrEnded"})if(!(receipt[key] is bool))return;
                if((bool)receipt["authenticationCapture"]==(bool)receipt["textCaptureRequested"])return;
                if(coverage=="observed_complete"&&(outcome!="completed"||!(bool)receipt["stdoutEnded"]||!(bool)receipt["stderrEnded"]))return;
                var row=new Dictionary<string,object>{{"captureId",id.ToString("N")},{"outcome",outcome},{"coverage",coverage},
                    {"authenticationCapture",receipt["authenticationCapture"]},{"textCaptureRequested",receipt["textCaptureRequested"]},
                    {"stdoutEnded",receipt["stdoutEnded"]},{"stderrEnded",receipt["stderrEnded"]},
                    {"downstreamAttribution","shared_queue_evictions"},{"deliveryVerified",false},{"parentId",CurrentId}};
                foreach(string key in new[]{"stdoutLines","stderrLines","stdoutTruncatedLines","stderrTruncatedLines","stdoutTruncatedChars","stderrTruncatedChars",
                    "stdoutBufferOmittedLines","stderrBufferOmittedLines","stdoutBufferOmittedChars","stderrBufferOmittedChars","stdoutRetainedChars","stderrRetainedChars",
                    "ingressEvictedLines","downstreamEvictedLines","drainedLines","reportCallReturns","reportCallFailures","finalDiscardedLines","remainingLines"}){
                    object value=receipt[key];if(!(value is long)&&!(value is int))return;
                    long count=Convert.ToInt64(value);if(count<0)return;row[key]=count;
                }
                if(coverage=="observed_complete"){
                    foreach(string key in new[]{"stdoutTruncatedLines","stderrTruncatedLines","stdoutBufferOmittedLines","stderrBufferOmittedLines",
                        "ingressEvictedLines","downstreamEvictedLines","reportCallFailures","finalDiscardedLines","remainingLines"})
                        if((long)row[key]!=0)return;
                }
                Event("hytale_capture_health",row);
            }catch{}
        }
        public static void HytaleForwardingHealth(IDictionary receipt) {
            if(!enabled||receipt==null)return;
            try{
                string phase=receipt["phase"] as string,coverage=receipt["coverage"] as string;
                if(phase!="result"&&phase!="tick"&&phase!="dispose"&&phase!="discard")return;
                if(coverage!="partial"&&coverage!="unknown"&&coverage!="forward_calls_returned")return;
                Guid id;if(!(receipt["forwardingId"] is string)||!Guid.TryParse((string)receipt["forwardingId"],out id)||!(receipt["terminal"] is bool))return;
                object remaining=receipt["remainingLines"];
                if(remaining!=null&&!(remaining is long)&&!(remaining is int))return;
                long? pending=remaining==null?(long?)null:Convert.ToInt64(remaining);if(pending<0)return;
                var row=new Dictionary<string,object>{{"forwardingId",id.ToString("N")},{"phase",phase},{"terminal",receipt["terminal"]},
                    {"remainingLines",pending},{"coverage",coverage},{"producerState","not_assessed"},{"deliveryVerified",false},{"stage","gui_forwarding"},{"parentId",CurrentId}};
                foreach(string key in new[]{"attempts","enqueueReturns","enqueueFailures","sourceFailures","unavailable","blank","truncatedLines","truncatedChars","drainedLines","passes","coalescedPasses"}){
                    object value=receipt[key];if(!(value is long)&&!(value is int))return;
                    long count=Convert.ToInt64(value);if(count<0)return;row[key]=count;
                }
                if((long)row["attempts"]!=(long)row["enqueueReturns"]+(long)row["enqueueFailures"]+(long)row["unavailable"]+(long)row["blank"])return;
                if(coverage=="forward_calls_returned"&&(!pending.HasValue||pending.Value!=0||(long)row["enqueueFailures"]!=0||(long)row["sourceFailures"]!=0||(long)row["unavailable"]!=0||(long)row["truncatedLines"]!=0))return;
                Event("hytale_forwarding_health",row);
            }catch{}
        }
        public static void CustomScriptOutcome(string outcome,string kind,string status,int? exitCode,bool? pipelineSucceeded,string processRelease) {
            if(!enabled)return;
            switch(outcome){case "missing":case "invoked":case "returned":case "failed":break;default:return;}
            switch(kind){case "batch":case "direct":case "unknown":break;default:return;}
            switch(status){case "not_invoked":case "attempted":case "exit_known":case "exit_unknown":case "failed":break;default:return;}
            switch(processRelease){case "not_received":case "returned":case "unconfirmed":break;default:return;}
            if((status=="exit_known")!=exitCode.HasValue)return;
            try{Event("custom_script_outcome",new Dictionary<string,object>{{"outcome",outcome},{"kind",kind},{"status",status},{"exitCode",exitCode},{"pipelineSucceeded",pipelineSucceeded},{"processRelease",processRelease},{"gameActionVerified",false},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigModelOutcome(string outcome,string format,string reason,int observedEntries,int inputCharacters) {
            if(!enabled)return;
            switch(outcome){case "ready":case "raw":case "cancelled":case "failed":break;default:return;}
            switch(format){case "json":case "xml":case "lua":case "ini":case "cfg":case "conf":case "properties":case "txt":case "other":break;default:return;}
            switch(reason){case "none":case "empty":case "no_editable":case "unsupported_format":case "parse_failed":case "mixed_xml":case "depth_limit":case "entry_limit":case "size_limit":case "unknown":break;default:return;}
            if(observedEntries<0||inputCharacters<0)return;
            try{Event("config_model_outcome",new Dictionary<string,object>{{"outcome",outcome},{"format",format},{"reason",reason},{"observedEntries",observedEntries},{"inputCharacters",inputCharacters},{"jsonCharacterLimit",1048576},{"jsonPathDepthLimit",128},{"jsonScalarEntryMaximum",50001},{"parentId",CurrentId}});}catch{}
        }
        public static void MinecraftBatchDiscovery(string outcome,int considered,int absent,int empty,int unreadable,int unsupported,int recognized,int unvisited,string failureKind) {
            if(!enabled)return;
            switch(outcome){case "folder_absent":case "folder_unavailable":case "candidate_unavailable":case "fallback":case "fallback_uncertain":case "recognized":break;default:return;}
            switch(failureKind){case "none":case "probe":case "access":case "io":case "other":break;default:return;}
            if(considered<0||considered>3||absent<0||empty<0||unreadable<0||unsupported<0||recognized<0||recognized>1||unvisited<0||unvisited>3)return;
            if((long)absent+empty+unreadable+unsupported+recognized!=considered||considered+unvisited!=3)return;
            try{Event("minecraft_batch_discovery",new Dictionary<string,object>{{"outcome",outcome},{"considered",considered},{"absent",absent},{"empty",empty},{"unreadable",unreadable},{"unsupported",unsupported},{"recognized",recognized},{"unvisited",unvisited},{"failureKind",failureKind},{"parentId",CurrentId}});}catch{}
        }
        public static void WriterAvailability(string owner,string state,long? writerId) {
            if(!enabled || (owner!="bot" && owner!="program"))return;
            switch(state){case "not_requested":case "unavailable":case "not_started":case "start_failed":case "running":case "blocked":case "draining":case "drained":case "released":case "maintenance_paused":case "maintenance_wait":case "stopped_unconfirmed":break;default:return;}
            try{Event("log_writer_availability",new Dictionary<string,object>{{"owner",owner},{"state",state},{"writerId",writerId.HasValue && writerId.Value>0?(object)writerId.Value:null}});}catch{}
        }
        // The existing metrics worker owns identity probes and terminal-once
        // publication. This recorder bridge only copies reviewed scalar facts;
        // it never starts tracing, retries probes or certifies disk delivery.
        // Copy only the native loss schema. Never serialize a caller's arbitrary
        // object graph, exception text, session name, handle or process identity.
        static object SafeDiskLossSources(object raw) {
            var values=raw as IList;if(values==null || values.Count>6)return null;
            var result=new List<object>();var seen=new HashSet<string>();
            foreach(object item in values){
                var entry=item as IDictionary;if(entry==null)return null;string source=entry["source"] as string;
                string phase=source=="session_query"?"query":source=="session_flush"?"flush":source=="final_seal"?"seal":source=="cleanup_stop"?"cleanup":source=="consumer_header" || source=="correlation_buffer"?"buffer":null;
                if(phase==null || !seen.Add(source))return null;
                var safe=new Dictionary<string,object>{{"source",source}};
                foreach(string name in new[]{"latest","lastSupplied","firstReportedLoss","firstFailure"}){
                    object value=entry[name];if(value==null){safe[name]=null;continue;}
                    var obs=value as IDictionary;if(obs==null || (string)obs["source"]!=source || (string)obs["phase"]!=phase)return null;
                    string status=obs["status"] as string,kind=obs["errorKind"] as string;
                    if(status!="available" && status!="missing" && status!="api_error" && status!="exception")return null;
                    if(kind!="none" && kind!="native" && kind!="io" && kind!="invalid_operation" && kind!="other")return null;
                    var copy=new Dictionary<string,object>{{"source",source},{"phase",phase},{"status",status},{"errorKind",kind},{"deliveryCertified",false}};
                    foreach(string number in new[]{"apiError","eventsLost","realTimeBuffersLost","logBuffersLost","buffersWritten","headerBuffersLost","buffersRead"}){
                        object n=obs[number];if(n!=null && (!(n is uint || n is int || n is long)||Convert.ToInt64(n)<0||Convert.ToInt64(n)>UInt32.MaxValue))return null;
                        if(number=="apiError" && n!=null && Convert.ToInt64(n)==0)return null;
                        copy[number]=n;
                    }
                    object loss=obs["hasReportedLoss"];if(loss!=null && !(loss is bool))return null;copy["hasReportedLoss"]=loss;
                    object duration=obs["executionMs"];if(!(duration is double))return null;double elapsed=(double)duration;if(Double.IsNaN(elapsed)||Double.IsInfinity(elapsed)||elapsed<0)return null;copy["executionMs"]=elapsed;
                    object thread=obs["callingManagedThreadId"];if(!(thread is int)|| (int)thread<=0)return null;copy["callingManagedThreadId"]=thread;
                    foreach(string date in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=obs[date] as string;
                        if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;copy[date]=at.ToString("o");}
                    safe[name]=copy;
                }
                result.Add(safe);
            }
            return result;
        }
        // Capacity is copied from the same owner/sequence as loss evidence.
        // Missing legacy fields stay unknown. Reject arbitrary text, addresses,
        // identities and malformed numeric/date data rather than serialize it.
        static object SafeDiskCapacitySources(object raw) {
            if(raw==null)return null;var values=raw as IList;if(values==null || values.Count>2)return null;
            var result=new List<object>();var seen=new HashSet<string>();
            foreach(object value in values){
                var entry=value as IDictionary;if(entry==null)return null;
                string source=entry["source"] as string,status=entry["status"] as string;
                if((source!="correlation" && source!="ledger") || !seen.Add(source))return null;
                if(status!="unknown" && status!="no_failure" && status!="observed")return null;
                var safe=new Dictionary<string,object>{{"source",source},{"status",status},{"snapshot",null}};
                if(status=="observed"){
                    var obs=entry["snapshot"] as IDictionary;if(obs==null || (string)obs["source"]!=source)return null;
                    string category=obs["category"] as string;
                    string options=source=="correlation"?"|processes|threads|requests|transfers|process_starts|unresolved|other|":"|events|disks|other|";
                    if(category==null || options.IndexOf("|"+category+"|",StringComparison.Ordinal)<0)return null;
                    var copy=new Dictionary<string,object>{{"source",source},{"category",category},{"deliveryCertified",false}};
                    foreach(string key in new[]{"occupancy","capacity","processes","threads","requests","transfers","process_starts","unresolved","pending","profiles","owners","eventQpc","callingManagedThreadId"}){
                        object n=obs[key];if(n!=null && (!(n is int || n is long)||Convert.ToInt64(n)<0))return null;copy[key]=n;
                    }
                    object duration=obs["observationMs"];if(!(duration is double)||Double.IsNaN((double)duration)||Double.IsInfinity((double)duration)||(double)duration<0)return null;copy["observationMs"]=duration;
                    foreach(string date in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=obs[date] as string;
                        if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;copy[date]=at.ToString("o");}
                    safe["snapshot"]=copy;
                }else if(entry["snapshot"]!=null)return null;
                result.Add(safe);
            }return result;
        }
        public static void ProfileDiskTraceLoss(IDictionary input) {
            if(!enabled || input==null)return;
            try{
                Guid id;string owner=input["OwnerId"] as string,parent=input["ParentId"] as string,transition=input["Transition"] as string,phase=input["Phase"] as string;
                if(!Guid.TryParseExact(owner,"N",out id))return;if(!Guid.TryParseExact(parent,"N",out id))parent=null;
                if(transition!="failure" && transition!="cleanup_returned")return;
                if(phase!="Idle" && phase!="Warmup" && phase!="Continuous" && phase!="Measuring" && phase!="Draining" && phase!="Unavailable" && phase!="CleanupPending")return;
                object sequence=input["FailureSequence"],retained=input["BundleRetained"];
                if(!(sequence is long || sequence is int)||Convert.ToInt64(sequence)<1 || !(retained is bool))return;
                object before=SafeDiskLossSources(input["BeforeSources"]),cleanup=SafeDiskLossSources(input["CleanupSources"]);if(before==null || cleanup==null)return;
                object capacityBefore=SafeDiskCapacitySources(input["BeforeCapacity"]),capacityCleanup=SafeDiskCapacitySources(input["CleanupCapacity"]);
                object capacityMs=input["CapacityObservationMs"];
                if(capacityMs!=null && (!(capacityMs is double)||Double.IsNaN((double)capacityMs)||Double.IsInfinity((double)capacityMs)||(double)capacityMs<0))capacityMs=null;
                Event("disk_trace_loss",new Dictionary<string,object>{{"ownerId",owner},{"parentId",parent},{"transition",transition},{"phase",phase},{"failureSequence",sequence},{"bundleRetained",retained},{"beforeSources",before},{"cleanupSources",cleanup},{"beforeCapacity",capacityBefore},{"cleanupCapacity",capacityCleanup},{"capacityObservationMs",capacityMs}});
            }catch{} // Optional evidence must not replace a trace/cleanup error.
        }
        public static void ProfileDiskIntervalHealth(IDictionary input) {
            if(!enabled || input==null)return;
            try {
                var data=new Dictionary<string,object>();Guid id;
                foreach(string name in new[]{"OwnerId","EpisodeId","ParentId"}) {
                    string value=input[name] as string;
                    if(!Guid.TryParseExact(value,"N",out id)){if(name!="ParentId")return;value=null;}
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=value;
                }
                foreach(string name in new[]{"Scope","State","Reason","Transport","Transition"}) {
                    string value=input[name] as string;
                    string options=name=="Scope"?"|interval|phase_failure|worker_stop|":name=="State"?"|healthy|limited|unknown|inactive|":name=="Transport"?"|delivered|uncertified|unavailable|unknown|":name=="Transition"?"|limited|summary|recovered|ended|":"|complete|attribution_gap|frame_unavailable|frame_missing|generation_changed|root_quality_blocked|profile_baseline|accounting_unknown|transport_unavailable|worker_stopped|";
                    if(value==null || options.IndexOf("|"+value+"|",StringComparison.Ordinal)<0)return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=value;
                }
                foreach(string name in new[]{"AccountingComplete","IntervalConsumed"}) {
                    object value=input[name];if(value!=null && !(value is bool))return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=value;
                }
                foreach(string name in new[]{"UnknownCompletions","OwnedUnresolvedCompletions","ExcludedUnrelatedCompletions","Valid","Unavailable","Ambiguous","Baseline","Stopped","MissingFrames","GenerationMismatches","RootQualityOverrides","MergedIntervals","LimitedIntervals","Recoveries","ChangedReasons","CallingManagedThreadId"}) {
                    object value=input[name];if(value!=null && (!(value is int || value is long)||Convert.ToInt64(value)<0))return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=value;
                }
                foreach(string name in new[]{"StartSeconds","EndSeconds","CorrelationExecutionMs","AccountingExecutionMs","MergeExecutionMs","EpisodeElapsedMs","PreviousObserverExecutionMs"}) {
                    object value=input[name];
                    if(value!=null){if(!(value is double || value is int || value is long))return;double n=Convert.ToDouble(value);if(Double.IsNaN(n)||Double.IsInfinity(n)||n<0)return;value=n;}
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=value;
                }
                foreach(string name in new[]{"StartedAtUtc","EndedAtUtc","EpisodeStartedAtUtc"}) {
                    DateTime time;string value=input[name] as string;
                    if(value==null || !DateTime.TryParseExact(value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out time)||time.Kind!=DateTimeKind.Utc)return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=time.ToString("o");
                }
                // Sample merge is not UI application or accepted history. No raw
                // result detail, profile identity, event payload or rate copied.
                Event("disk_interval_health",data);
            }catch{} // Independent REC cannot alter an already consumed result.
        }
        public static void ProfileDiskVerification(IDictionary input) {
            if(!enabled || input==null)return;
            try {
                Guid id;string attempt=input["AttemptId"] as string,parent=input["ParentId"] as string;
                if(!Guid.TryParseExact(attempt,"N",out id))return;
                if(!Guid.TryParseExact(parent,"N",out id))parent=null;
                string outcome=input["Outcome"] as string,reason=input["LastRefusal"] as string;
                if(outcome!="started" && outcome!="verified" && outcome!="failed" && outcome!="discarded" && outcome!="cancelled")return;
                switch(reason){case "none":case "probe_unavailable":case "probe_no_result":case "probe_exception":case "creation_mismatch":case "trace_lifetime_missing":case "trace_lifetime_changed":case "stale_or_conflicting":case "legacy_refusal":break;default:return;}
                var data=new Dictionary<string,object>{{"attemptId",attempt},{"parentId",parent},{"outcome",outcome},{"lastRefusal",reason},{"transportDeliveryCertified",false},{"ratesPublished",false}};
                foreach(string name in new[]{"Attempts","Refused","Expected","Verified","CallingManagedThreadId"}) {
                    object raw=input[name];if(!(raw is int || raw is long) || Convert.ToInt64(raw)<0)return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=Convert.ToInt64(raw);
                }
                foreach(string name in new[]{"ElapsedMs","ExecutionMs"}) {
                    object raw=input[name];if(!(raw is double || raw is int || raw is long))return;
                    double value=Convert.ToDouble(raw);if(Double.IsNaN(value)||Double.IsInfinity(value)||value<0)return;
                    data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=Math.Round(value,3);
                }
                foreach(string name in new[]{"StartedAtUtc","EndedAtUtc"}) {
                    object raw=input[name];DateTime time;
                    if(raw==null){if(name=="StartedAtUtc" || outcome!="started")return;data["endedAtUtc"]=null;}
                    else {if(!(raw is string)||!DateTime.TryParseExact((string)raw,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out time)||time.Kind!=DateTimeKind.Utc)return;
                        data[Char.ToLowerInvariant(name[0])+name.Substring(1)]=time.ToString("o");}
                }
                object code=input["LastNativeError"];
                if(code!=null && (!(code is uint || code is int || code is long)||Convert.ToInt64(code)<=0||Convert.ToInt64(code)>UInt32.MaxValue))return;
                data["lastNativeError"]=code;
                Event("disk_identity_verification",data);
            }catch{} // Recording failure cannot replace a process/cleanup error.
        }
        public static void LogCleanupRelease(string owner,string phase,string transition,string lastFailure,DateTime started,DateTime at,double elapsed,double execution,double retryWait,int attempts,int failures,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(phase!="recorder_lease" && phase!="storage_lease" && phase!="writers")return;
            if(transition!="requested" && transition!="blocked" && transition!="released")return;
            try{Event("log_cleanup_release",new Dictionary<string,object>{{"ownerId",owner},{"phase",phase},{"transition",transition},{"lastFailureType",MaintenanceErrorKind(lastFailure)},{"phaseStartedAtUtc",started.ToUniversalTime().ToString("o")},{"transitionAtUtc",at.ToUniversalTime().ToString("o")},
                {"phaseElapsedMs",SafeCleanupDuration(elapsed)},{"executionMs",SafeCleanupDuration(execution)},{"retryWaitMs",SafeCleanupDuration(retryWait)},{"attempts",Math.Max(0,attempts)},{"failedAttempts",Math.Max(0,failures)},{"managedReleaseConfirmed",transition=="released"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        // Native graphs bind this delegate without a PowerShell callback or a
        // dependency from the standalone graph assembly onto this recorder.
        static Dictionary<string,object> SafeGraphRetention(IDictionary raw){
            if(raw==null)return null;Guid id;string owner=raw["ownerId"] as string,status=raw["status"] as string;
            if((status!="available" && status!="disposed") || !Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"ownerId",owner},{"status",status}};
            foreach(string key in new[]{"windowReferences","observationReferences","bucketReferences","historyReferences","workspaceCallbacks","detailFormReferences","cleanupCallbacks","timersAcquired","timerDisposeReturned","cleanupAttempts","cleanupFailures","cleanupReturned","ownerManagedThreadId","callingManagedThreadId"}){
                object n=raw[key];if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if(!(raw["timerReleasePending"] is bool))return null;safe["timerReleasePending"]=raw["timerReleasePending"];
            if(raw["detailFormDisposed"]!=null && !(raw["detailFormDisposed"] is bool))return null;safe["detailFormDisposed"]=raw["detailFormDisposed"];
            object duration=raw["snapshotMs"];if(!(duration is double)||Double.IsNaN((double)duration)||Double.IsInfinity((double)duration)||(double)duration<0)return null;safe["snapshotMs"]=duration;
            foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[key] as string;
                if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            return safe; // Never copy captions, timelines, windows or callback targets.
        }
        // The graph owns these observations; this bridge copies only reviewed
        // scalars. A callback return records managed drawing work, never physical
        // presentation, provider recovery or atomic application of every field.
        // Optional provenance is independently validated: a malformed link must
        // not erase otherwise valid series ages or the original graph outcome.
        static Dictionary<string,object> SafeGraphHardwareSource(IDictionary raw,object sourceSeconds,string seriesStatus){
            string status=raw["hardwareSourceStatus"] as string;
            if(status==null)status="missing";
            if(Array.IndexOf(new[]{"available","missing","not_applicable","not_assessed","invalid"},status)<0)return null;
            var safe=new Dictionary<string,object>{{"hardwareSourceStatus",status},{"hardwareDeviceMeasurementAgeSeconds",null},{"hardwareCurrentHelperOwnership","not_assessed"},{"hardwareProviderHealthVerified",false}};
            if(status!="available")return safe;
            if(seriesStatus!="available"||!(raw["hardwareSourceSeconds"] is double)||sourceSeconds==null||(double)raw["hardwareSourceSeconds"]!=(double)sourceSeconds)return null;
            string role=raw["hardwareMetricRole"] as string;if(role!="gpu_field"&&role!="cpu_temperature")return null;
            safe["hardwareMetricRole"]=role;safe["hardwareSourceSeconds"]=raw["hardwareSourceSeconds"];
            Guid id;foreach(string key in new[]{"hardwareCacheId","hardwareRefreshId","hardwareOverallAttemptId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return null;safe[key]=text;}
            string child=raw["hardwareProbeStatus"] as string;
            if(Array.IndexOf(new[]{"available","missing","invalid","outside_call","wrong_thread","wrong_owner","owner_unknown"},child)<0)return null;safe["hardwareProbeStatus"]=child;
            bool known=child=="available";
            foreach(string key in new[]{"hardwareRefreshStartedAtTicks","hardwareRefreshEndedAtTicks","hardwareProbeStartedAtTicks","hardwareProbeEndedAtTicks"}){
                object value=raw[key];if(key.StartsWith("hardwareProbe",StringComparison.Ordinal)&&!known){if(value!=null)return null;safe[key]=null;continue;}
                if(!(value is long||value is int)||Convert.ToInt64(value)<0)return null;safe[key]=value;
            }
            long start=Convert.ToInt64(safe["hardwareRefreshStartedAtTicks"]),end=Convert.ToInt64(safe["hardwareRefreshEndedAtTicks"]);if(end<start)return null;
            if(known&&(Convert.ToInt64(safe["hardwareProbeStartedAtTicks"])<start||Convert.ToInt64(safe["hardwareProbeEndedAtTicks"])>end||Convert.ToInt64(safe["hardwareProbeEndedAtTicks"])<Convert.ToInt64(safe["hardwareProbeStartedAtTicks"])))return null;
            foreach(string key in new[]{"hardwareProbeOwnerId","hardwareProbeCallId","hardwareProbeId"}){object value=raw[key];if(!known){if(value!=null)return null;safe[key]=null;continue;}string text=value as string;if(!Guid.TryParseExact(text,"N",out id))return null;safe[key]=text;}
            foreach(string key in new[]{"hardwareProbeRetainedAtReturn","hardwareProbeApplied"}){object value=raw[key];if(known?!(value is bool):value!=null)return null;safe[key]=value;}
            string outcome=raw["hardwareProbeOutcome"] as string;
            if(known?Array.IndexOf(new[]{"absent","valid","partial","unsupported","malformed","nonzero","timeout","failed","cancelled","not_started","cleanup_pending","cleanup_returned"},outcome)<0:raw["hardwareProbeOutcome"]!=null)return null;safe["hardwareProbeOutcome"]=outcome;
            return safe;
        }
        static Dictionary<string,object> SafeGraphSeries(IDictionary raw){
            if(raw==null)return null;
            string status=raw["status"] as string,quality=raw["quality"] as string,reading=raw["readingQuality"] as string;
            if(status!="available"&&status!="waiting"&&status!="not_configured")return null;
            string[] qualities={"valid","unavailable","stale","baseline","stopped","ambiguous"};
            if(status=="available"?(Array.IndexOf(qualities,quality)<0||Array.IndexOf(qualities,reading)<0):(quality!=status||raw["readingQuality"]!=null))return null;
            var safe=new Dictionary<string,object>{{"status",status},{"quality",quality},{"readingQuality",reading},{"ageBasis","history_query_clock"},{"deviceMeasurementAgeSeconds",null}};
            foreach(string key in new[]{"querySeconds","observationSeconds","sourceSeconds","observationAgeSeconds","lastNumericSourceAgeSeconds","latestValidSourceAgeSeconds"}){
                object n=raw[key];if(n!=null&&(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0))return null;safe[key]=n;
            }
            if(status!="available"){
                foreach(string key in new[]{"observationSeconds","sourceSeconds","observationAgeSeconds","lastNumericSourceAgeSeconds","latestValidSourceAgeSeconds"})if(safe[key]!=null)return null;
                if(status=="not_configured"&&safe["querySeconds"]!=null)return null;
            }else{
                foreach(string key in new[]{"querySeconds","observationSeconds","sourceSeconds","observationAgeSeconds"})if(safe[key]==null)return null;
                double query=(double)safe["querySeconds"],observation=(double)safe["observationSeconds"],source=(double)safe["sourceSeconds"];
                if(source>observation||observation>query||Math.Abs(query-observation-(double)safe["observationAgeSeconds"])>0.000001)return null;
                if(safe["lastNumericSourceAgeSeconds"]!=null&&Math.Abs(query-source-(double)safe["lastNumericSourceAgeSeconds"])>0.000001)return null;
                if(reading=="valid"&&safe["lastNumericSourceAgeSeconds"]==null)return null;
            }
            var hardware=SafeGraphHardwareSource(raw,safe["sourceSeconds"],status);
            if(hardware==null)safe["hardwareSourceStatus"]="invalid";
            else foreach(var pair in hardware)safe[pair.Key]=pair.Value;
            return safe;
        }
        // Capacity is a completed calculation, not a retained fourth window.
        // Last-observation helper IDs and selected earlier-valid capacity time
        // have different scopes; absent selected provenance stays unknown.
        static void GraphSelectedSource(IDictionary raw,Dictionary<string,object> capacity,bool valid){
            capacity["selectedSourceContextStatus"]="invalid";
            try{
            string status=raw["selectedSourceContextStatus"] as string;
            capacity["selectedSourceContextStatus"]=status==null||status=="missing"?"missing":"invalid";
            if(status==null||status=="missing")return;
            if(status=="not_selected"){if(!valid)capacity["selectedSourceContextStatus"]="not_selected";return;}
            if(status!="available"||!valid)return;
            var input=new System.Collections.Hashtable();
            foreach(string key in new[]{"status","quality","readingQuality","querySeconds","observationSeconds","sourceSeconds","observationAgeSeconds","lastNumericSourceAgeSeconds","latestValidSourceAgeSeconds",
                "hardwareSourceStatus","hardwareMetricRole","hardwareSourceSeconds","hardwareCacheId","hardwareRefreshId","hardwareOverallAttemptId","hardwareRefreshStartedAtTicks","hardwareRefreshEndedAtTicks","hardwareProbeStatus","hardwareProbeOwnerId","hardwareProbeCallId","hardwareProbeId","hardwareProbeStartedAtTicks","hardwareProbeEndedAtTicks","hardwareProbeOutcome","hardwareProbeRetainedAtReturn","hardwareProbeApplied"})
                input[key]=raw["selectedSource"+Char.ToUpperInvariant(key[0])+key.Substring(1)];
            var selected=SafeGraphSeries(input);
            if(selected==null||(string)selected["status"]!="available"||(string)selected["quality"]!="valid"||(string)selected["readingQuality"]!="valid"||
                !(selected["latestValidSourceAgeSeconds"] is double)||(double)selected["querySeconds"]!=(double)capacity["querySeconds"]||(double)selected["observationSeconds"]>(double)capacity["observationSeconds"]||Math.Abs((double)selected["sourceSeconds"]-(double)capacity["selectedCapacitySourceSeconds"])>0.000001||
                (double)selected["latestValidSourceAgeSeconds"]!=(double)capacity["selectedCapacitySourceAgeSeconds"])return;
            foreach(var pair in selected)capacity["selectedSource"+Char.ToUpperInvariant(pair.Key[0])+pair.Key.Substring(1)]=pair.Value;
            capacity["selectedSourceContextStatus"]="available";
            // Canonical export promotes only separately validated candidate
            // evidence. A bad optional receipt preserves the capacity decision,
            // timing and last-observation context; it never borrows those IDs.
            string provenance=(string)selected["hardwareSourceStatus"];
            capacity["selectedCapacityProvenance"]=provenance;
            capacity["selectedCapacityHardwareCacheId"]=provenance=="available"?selected["hardwareCacheId"]:null;
            }catch{capacity["selectedSourceContextStatus"]="invalid";} // Optional evidence cannot erase valid capacity/parent facts.
        }
        static Dictionary<string,object> SafeGraphCapacity(IDictionary raw,string role){
            if(raw==null)return null;var safe=SafeGraphSeries(raw);if(safe==null)return null;
            if((string)raw["capacityRole"]!=role)return null;safe["capacityRole"]=role;
            string query=raw["capacityQuery"] as string,choice=raw["capacityChoice"] as string;
            if(Array.IndexOf(new[]{"not_configured","no_source","returned"},query)<0||Array.IndexOf(new[]{"not_configured","shared_rate_scale","capacity_fresh","capacity_last_known","fixed_scale","observed_usage","default_scale"},choice)<0)return null;
            if(query=="returned"?(string)safe["status"]=="not_configured":query=="not_configured"?(string)safe["status"]!="not_configured":(string)safe["status"]!="waiting")return null;
            foreach(string key in new[]{"calculationRevision","calculationBindingRevision"}){object n=raw[key];if(!(n is long)||(long)n<0)return null;safe[key]=n;}
            foreach(string key in new[]{"capacityHasValidValue","capacityHasPositiveValue"}){if(!(raw[key] is bool))return null;safe[key]=raw[key];}
            bool valid=(bool)safe["capacityHasValidValue"],positive=(bool)safe["capacityHasPositiveValue"];
            if(positive&&!valid||query!="returned"&&valid)return null;
            object fresh=raw["capacityFreshAtQuery"];if(query=="returned"?!(fresh is bool):fresh!=null)return null;safe["capacityFreshAtQuery"]=fresh;
            foreach(string key in new[]{"selectedCapacitySourceAgeSeconds","selectedCapacitySourceSeconds"}){object n=raw[key];if(valid?!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0:n!=null)return null;safe[key]=n;}
            if(valid&&(safe["querySeconds"]==null||Math.Abs((double)safe["querySeconds"]-(double)safe["selectedCapacitySourceSeconds"]-(double)safe["selectedCapacitySourceAgeSeconds"])>0.000001))return null;
            if(valid&&(safe["latestValidSourceAgeSeconds"]==null||(double)safe["latestValidSourceAgeSeconds"]!=(double)safe["selectedCapacitySourceAgeSeconds"]))return null;
            if(choice=="capacity_fresh"&&(!positive||!(fresh is bool)||(bool)fresh==false)||choice=="capacity_last_known"&&(!positive||!(fresh is bool)||(bool)fresh))return null;
            if((choice=="capacity_fresh"||choice=="capacity_last_known")&&query!="returned"||choice=="shared_rate_scale"&&role!="primary")return null;
            if((string)raw["selectedCapacityProvenance"]!="not_assessed")return null;
            safe["capacityQuery"]=query;safe["capacityChoice"]=choice;safe["selectedCapacityProvenance"]="not_assessed";
            safe["hardwareProvenanceScope"]="last_observation";safe["selectedCapacityHardwareCacheId"]=null;
            GraphSelectedSource(raw,safe,valid);
            return safe;
        }
        static string GraphSelectedDescription(IDictionary<string,object> context){
            if((string)context["selectedSourceContextStatus"]!="available")return "Selected candidate source context is "+context["selectedSourceContextStatus"]+"; ECC did not substitute the latest observation's helper/cache IDs.";
            string status=(string)context["selectedCapacityProvenance"];
            if(status!="available")return "ECC retained the selected valid candidate's observation/source chronology; its hardware provenance is "+status+". Latest-observation IDs were not substituted.";
            string description="ECC linked the exact selected valid capacity candidate to its cached provider call and overall publication (cache "+context["selectedSourceHardwareCacheId"]+", refresh "+context["selectedSourceHardwareRefreshId"]+", overall attempt "+context["selectedSourceHardwareOverallAttemptId"]+").";
            description+=(string)context["selectedSourceHardwareProbeStatus"]=="available"?" That candidate's optional GPU helper ended "+context["selectedSourceHardwareProbeOutcome"]+"; selected row="+context["selectedSourceHardwareProbeApplied"]+", owner retained at that return="+context["selectedSourceHardwareProbeRetainedAtReturn"]+" (helper call "+context["selectedSourceHardwareProbeCallId"]+").":" That candidate's attached GPU receipt is "+context["selectedSourceHardwareProbeStatus"]+"; no latest helper was borrowed.";
            return description+" Stored Valid candidate quality does not certify current display/device freshness, exclusive provider selection, current helper ownership or physical presentation.";
        }
        static string GraphCapacityDescription(object raw){
            var context=raw as IDictionary<string,object>;if(context==null)return "capacity calculation unavailable";
            string choice=(string)context["capacityChoice"];
            string reason=choice=="capacity_fresh"?"ECC used a positive valid capacity with a fresh latest observation":choice=="capacity_last_known"?"ECC used an earlier positive valid capacity as last known":choice=="fixed_scale"?"ECC kept the configured fixed scale":choice=="observed_usage"?"ECC fell back to the observed usage range because this calculation had no positive capacity":choice=="shared_rate_scale"?"ECC used the shared rate scale, overriding the capacity calculation":choice=="not_configured"?"This series is not configured":"ECC used the existing default scale because no positive capacity or observed usage range was available";
            return reason+"; capacity query="+context["capacityQuery"]+", calculation/binding revisions="+context["calculationRevision"]+"/"+context["calculationBindingRevision"]+". The query's capacity candidate was valid="+context["capacityHasValidValue"]+", positive="+context["capacityHasPositiveValue"]+". Latest observation: "+GraphSeriesDescription(context)+" Selected valid candidate age="+(context["selectedCapacitySourceAgeSeconds"] is double?((double)context["selectedCapacitySourceAgeSeconds"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"s at the cached query clock":"unknown")+". "+GraphSelectedDescription(context)+" Last-observation IDs must not be substituted for the selected earlier capacity.";
        }
        static string GraphSeriesDescription(object raw){
            var context=raw as IDictionary<string,object>;if(context==null)return "source context unavailable";
            if((string)context["status"]!="available")return (string)context["status"];
            Func<object,string> age=value=>value is double?((double)value).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"s":"unknown";
            string source=" Hardware provenance is "+context["hardwareSourceStatus"]+".";
            if((string)context["hardwareSourceStatus"]=="available"){
                source=" ECC linked this retained hardware field to its admitted overall sample and cached provider call (cache "+context["hardwareCacheId"]+", refresh "+context["hardwareRefreshId"]+", overall attempt "+context["hardwareOverallAttemptId"]+").";
                source+=(string)context["hardwareProbeStatus"]=="available"?" At snapshot acquisition the optional GPU helper ended "+context["hardwareProbeOutcome"]+"; selected row="+context["hardwareProbeApplied"]+", owner retained at return="+context["hardwareProbeRetainedAtReturn"]+" (helper call "+context["hardwareProbeCallId"]+").":" Attached GPU helper evidence is "+context["hardwareProbeStatus"]+"; no global latest helper was substituted.";
                source+=" This describes the snapshot's GPU helper, including for CPU temperature; it does not identify a physical sensor measurement or certify current helper ownership.";
            }
            return "display quality="+context["quality"]+", stored reading quality="+context["readingQuality"]+", observation age="+age(context["observationAgeSeconds"])+", last numeric source age="+age(context["lastNumericSourceAgeSeconds"])+", latest valid source age="+age(context["latestValidSourceAgeSeconds"])+source;
        }
        public static void GraphConsumer(IDictionary raw) {
            try{
                if(raw==null)return;var safe=new Dictionary<string,object>();Guid id;
                foreach(string key in new[]{"ownerId","operationId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return;safe[key]=text;}
                var categories=new Dictionary<string,string[]>{
                    {"operation",new[]{"refresh","paint"}},{"outcome",new[]{"returned","failed","skipped_size","skipped_disposed"}},
                    {"phase",new[]{"projection","query","layout","invalidation","returned","disposed","paint_callback","paint_handlers","drawing"}},
                    {"transition",new[]{"initial","changed","recovered","slow","summary"}},{"surface",new[]{"overall_graph","profile_graph","other_graph"}},
                    {"errorType",new[]{"none","cancelled","disposed","access_denied","io","invalid_operation","other"}},
                    {"primaryQuality",new[]{"waiting","valid","unavailable","stale","baseline","stopped","ambiguous"}},
                    {"secondaryQuality",new[]{"not_configured","waiting","valid","unavailable","stale","baseline","stopped","ambiguous"}},
                    {"tertiaryQuality",new[]{"not_configured","waiting","valid","unavailable","stale","baseline","stopped","ambiguous"}}};
                foreach(var pair in categories){string text=raw[pair.Key] as string;if(Array.IndexOf(pair.Value,text)<0)return;safe[pair.Key]=text;}
                bool paint=(string)safe["operation"]=="paint";
                string phase=(string)safe["phase"];
                if(paint?((phase!="paint_callback"&&phase!="paint_handlers"&&phase!="drawing")||(string)safe["outcome"]=="skipped_disposed"):((phase=="paint_callback"||phase=="paint_handlers"||phase=="drawing")||(string)safe["outcome"]=="skipped_size"))return;
                foreach(string key in new[]{"sequence","startedAtTicks","endedAtTicks","callingManagedThreadId","bindingRevision","primaryRevision","secondaryRevision","tertiaryRevision","projectionRevision","invalidationRevision","suppressedOperations"}){
                    object value=raw[key];if(!(value is long||value is int)||Convert.ToInt64(value)<0)return;safe[key]=value;
                }
                if(Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"])||Convert.ToInt64(safe["sequence"])<1||Convert.ToInt64(safe["callingManagedThreadId"])<1)return;
                foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){if(!(raw[key] is DateTime)||((DateTime)raw[key]).Kind!=DateTimeKind.Utc)return;safe[key]=((DateTime)raw[key]).ToString("o");}
                foreach(string key in new[]{"executionMs","primaryObservationAgeSeconds","primaryMeasurementAgeSeconds"}){
                    object value=raw[key];if(value==null && key!="executionMs"){safe[key]=null;continue;}
                    if(!(value is double)||Double.IsNaN((double)value)||Double.IsInfinity((double)value)||(double)value<0)return;safe[key]=value;
                }
                if(!(raw["projectionMatchesBinding"] is bool))return;safe["projectionMatchesBinding"]=raw["projectionMatchesBinding"];
                if(paint){
                    foreach(string key in new[]{"entryPrimaryRevision","entrySecondaryRevision","entryTertiaryRevision","entryProjectionRevision","entryBindingRevision"}){object value=raw[key];if(!(value is long)||((long)value)<0)return;safe[key]=value;}
                    if(!(raw["cacheChangedDuringPaint"] is bool))return;safe["cacheChangedDuringPaint"]=raw["cacheChangedDuringPaint"];
                    safe["paintCallbackMs"]=safe["executionMs"];
                    foreach(string key in new[]{"paintHandlersMs","drawingMs"}){object value=raw[key];if(value==null && key=="drawingMs"){safe[key]=null;continue;}if(!(value is double)||Double.IsNaN((double)value)||Double.IsInfinity((double)value)||(double)value<0)return;safe[key]=value;}
                    foreach(string key in new[]{"queryMs","projectionMs","layoutMs","invalidationMs"})safe[key]=null;
                }else{
                    foreach(string key in new[]{"queriesAttempted","queriesReturned","windowsAssigned"}){if(!(raw[key] is int)||(int)raw[key]<0)return;safe[key]=raw[key];}
                    if((int)safe["queriesReturned"]>(int)safe["queriesAttempted"]||(int)safe["windowsAssigned"]>3)return;
                    foreach(string key in new[]{"projectionReturned","layoutReturned","invalidationAttempted","invalidationReturned"}){if(!(raw[key] is bool))return;safe[key]=raw[key];}
                    foreach(string key in new[]{"queryMs","projectionMs","layoutMs","invalidationMs"}){object value=raw[key];if(value==null){safe[key]=null;continue;}if(!(value is double)||Double.IsNaN((double)value)||Double.IsInfinity((double)value)||(double)value<0)return;safe[key]=value;}
                    safe["paintCallbackMs"]=null;
                }
                safe["parentId"]=RenderParent(raw["parentId"] as string);
                // A refresh may carry its admitting detail callback. Paint and
                // older producers have no such link, even on the same graph.
                string detailAction=raw["detailActionId"] as string;
                safe["detailActionId"]=!paint && detailAction!=null && detailAction.Length==32 && Guid.TryParseExact(detailAction,"N",out id)?id.ToString("N"):null;
                safe["providerHealth"]="not_assessed";safe["physicalPresentationVerified"]=false;safe["workerQueueWaitMs"]=null;safe["repaintQueueWaitMs"]=null;safe["cleanupMs"]=null;
                // Optional per-slot source context must not erase the existing
                // parent outcome for an older graph or one malformed child.
                foreach(string key in new[]{"primarySeries","secondarySeries","tertiarySeries","entryPrimarySeries","entrySecondarySeries","entryTertiarySeries","drawingPrimarySeries","drawingSecondarySeries","drawingTertiarySeries"}){
                    var input=raw[key] as IDictionary;var series=SafeGraphSeries(input);safe[key]=series;
                    safe[key+"Status"]=series!=null?"available":input!=null?"invalid":paint&&key.StartsWith("drawing",StringComparison.Ordinal)&&phase=="paint_handlers"?"not_reached":"missing";
                }
                safe["seriesContextScope"]="exit_cache";
                foreach(string key in new[]{"primaryCapacity","tertiaryCapacity","entryPrimaryCapacity","entryTertiaryCapacity","drawingPrimaryCapacity","drawingTertiaryCapacity"}){
                    var input=raw[key] as IDictionary;var capacity=SafeGraphCapacity(input,key.IndexOf("Primary",StringComparison.Ordinal)>=0||key=="primaryCapacity"?"primary":"tertiary");safe[key]=capacity;
                    safe[key+"Status"]=capacity!=null?"available":input!=null?"invalid":paint&&key.StartsWith("drawing",StringComparison.Ordinal)&&phase=="paint_handlers"?"not_reached":"missing";
                }
                safe["capacityContextScope"]="last_completed_calculation";
                if(DebugLoggingEnabled){
                    string duration=((double)safe["executionMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture);
                    string stage=phase=="query"?"reading retained history":phase=="projection"?"preparing display fields":phase=="layout"?"checking the detail layout":phase=="invalidation"?"requesting repaint":phase=="disposed"?"refusing refresh because the control is disposed":phase=="paint_handlers"?"running existing Paint handlers":phase=="drawing"?"drawing the cached windows":"finishing the requested work";
                    string message=paint?"ECC graph paint callback on its UI owner thread "+safe["callingManagedThreadId"]+" ended as "+safe["outcome"]+" while "+stage+" after "+duration+"ms (Paint handlers "+GraphConsumerDuration(safe["paintHandlersMs"])+", drawing "+GraphConsumerDuration(safe["drawingMs"])+"). It used cached history; callback return does not confirm physical screen presentation. Cache changed during the callback="+safe["cacheChangedDuringPaint"]+".":
                        "ECC graph refresh on its UI owner thread "+safe["callingManagedThreadId"]+" ended as "+safe["outcome"]+" while "+stage+" after "+duration+"ms: "+safe["queriesReturned"]+" of "+safe["queriesAttempted"]+" history queries returned and "+safe["windowsAssigned"]+" cached window slots were assigned. Display fields prepared="+safe["projectionReturned"]+", layout call returned="+safe["layoutReturned"]+", repaint request returned="+safe["invalidationReturned"]+". Query "+GraphConsumerDuration(safe["queryMs"])+", field preparation "+GraphConsumerDuration(safe["projectionMs"])+", layout "+GraphConsumerDuration(safe["layoutMs"])+", repaint request "+GraphConsumerDuration(safe["invalidationMs"])+". Earlier fields can change before a later failure; repaint admission does not confirm a paint callback.";
                    string sources=" Ages describe the cached history-query clock, not device measurement time or current paint time. Primary: "+GraphSeriesDescription(safe["primarySeries"])+". Secondary: "+GraphSeriesDescription(safe["secondarySeries"])+". Tertiary: "+GraphSeriesDescription(safe["tertiarySeries"])+".";
                    if(paint)sources+=" Callback-entry, drawing-start and exit cache contexts are separate; a returned or size-refused callback does not prove those samples were presented.";
                    sources+=" Capacity contexts describe the last completed scale calculation; a later failed query or rebind can leave an earlier revision. Primary capacity: "+GraphCapacityDescription(safe["primaryCapacity"])+" Tertiary capacity: "+GraphCapacityDescription(safe["tertiaryCapacity"]);
                    ActionLog(message+" Primary cached quality is "+safe["primaryQuality"]+"; projection matches current binding="+safe["projectionMatchesBinding"]+". Transition "+safe["transition"]+" after "+safe["suppressedOperations"]+" quiet operations (owner "+safe["ownerId"]+")."+sources,false,true);
                }
                if(enabled)Event("graph_consumer",safe);
            }catch{} // Optional diagnostics must preserve the original UI result/error.
        }
        static string GraphConsumerDuration(object value){return value is double?((double)value).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms":"not measured";}
        public static void GraphDetail(IDictionary input) {
            try {
                string owner=input["ownerId"] as string,action=input["actionId"] as string;
                Guid id;if(owner==null || owner.Length!=32 || action==null || action.Length!=32 || !Guid.TryParseExact(owner,"N",out id)||!Guid.TryParseExact(action,"N",out id))return;
                string operation=input["operation"] as string,outcome=input["outcome"] as string,phase=input["phase"] as string;
                if(operation!="open" && operation!="reuse" && operation!="initial_refresh" && operation!="timer_refresh" && operation!="cleanup")return;
                if(outcome!="started" && outcome!="returned" && outcome!="refused" && outcome!="failed" && outcome!="retained" && outcome!="released" && outcome!="timer_released" && outcome!="recovered" && outcome!="slow")return;
                if(phase!="preparation" && phase!="allocation" && phase!="initial_refresh" && phase!="history_refresh" && phase!="workspace_route" && phase!="timer_start" && phase!="cleanup")return;
                string error=DisplayRefreshErrorKind(input["originalError"] as string),cleanup=DisplayRefreshErrorKind(input["cleanupError"] as string);
                var rawRetention=input["graphRetention"] as IDictionary;var retention=SafeGraphRetention(rawRetention);
                string retentionStatus=rawRetention==null?"unsupported":retention!=null?"available":(rawRetention["status"] as string)=="wrong_thread"?"wrong_thread":"invalid";
                object elapsed=input["executionMs"] is double?SafeCleanupDuration((double)input["executionMs"]):null;
                var phases=input["phases"] as IDictionary;var safePhases=new Dictionary<string,object>();
                foreach(string name in new[]{"preparation","allocation","initial_refresh","history_refresh","workspace_route","timer_start","cleanup"})
                    if(phases!=null && phases.Contains(name))safePhases[name]=phases[name] is double?SafeCleanupDuration((double)phases[name]):null;
                bool failed=outcome=="failed" || outcome=="retained";
                // Human timings/slow notices are canonical Debug-only. Normal
                // first failure/recovery says what returned, without raw errors.
                if(failed)ActionLog("ECC graph detail "+(operation=="cleanup"?"cleanup could not confirm release":"work failed")+" on the UI thread while "+GraphDetailStage(phase)+"; cause "+error+", cleanup "+cleanup+". Any retained owner remains available for cleanup retry.",true);
                else if(outcome=="recovered")ActionLog("ECC graph detail history refresh returned after an earlier failure on the UI thread. This confirms the refresh call returned; provider health and painting remain unverified.",false);
                if(DebugLoggingEnabled && outcome=="started")ActionLog("ECC is "+(operation=="cleanup"?"closing the graph detail and attempting owned Timer release":operation=="reuse"?"asking the Workspace to reuse the existing graph detail":"opening graph detail, reading history and preparing its existing two-second refresh timer")+" on the UI thread (action "+action+").",false,true);
                if(DebugLoggingEnabled && outcome!="started")ActionLog("ECC graph detail "+operation+" on the UI thread ended as "+outcome+" while "+GraphDetailStage(phase)+". Elapsed time "+GraphConsumerDuration(elapsed)+". History refresh includes query and control preparation; route return does not confirm selection or paint (action "+action+"). "+(retention==null?"Passive graph ownership is "+retentionStatus+".":"The compact owner retains "+retention["windowReferences"]+" cached windows with "+retention["observationReferences"]+" observation references and "+retention["bucketReferences"]+" buckets, "+retention["historyReferences"]+" history reference and "+retention["workspaceCallbacks"]+" Workspace callback; detail-form references="+retention["detailFormReferences"]+", timer release pending="+retention["timerReleasePending"]+". "+retention["timerDisposeReturned"]+" Timer.Dispose calls returned from "+retention["timersAcquired"]+" acquisitions; returned disposal is not physical memory release proof. Passive snapshot took "+Convert.ToDouble(retention["snapshotMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms."),false,true);
                if(!enabled)return;
                Event(outcome=="started"?"graph_detail_start":"graph_detail",new Dictionary<string,object>{{"ownerId",owner},{"actionId",action},{"operation",operation},{"outcome",outcome},{"phase",phase},{"parentId",RenderParent(input["parentId"] as string)},
                    {"startedAtUtc",((DateTime)input["startedAtUtc"]).ToUniversalTime().ToString("o")},{"endedAtUtc",((DateTime)input["endedAtUtc"]).ToUniversalTime().ToString("o")},{"executionMs",elapsed},{"phaseMs",safePhases},
                    {"originalError",error},{"cleanupError",cleanup},{"formDisposed",input["formDisposed"] is bool?input["formDisposed"]:null},{"timerDisposeReturned",input["timerDisposeReturned"] is bool?input["timerDisposeReturned"]:null},
                    {"failedRefreshes",Math.Max(0,Convert.ToInt64(input["failedRefreshes"]))},{"refreshRecoveries",Math.Max(0,Convert.ToInt64(input["refreshRecoveries"]))},{"graphRetention",retention},{"graphRetentionSnapshotStatus",retentionStatus},
                    {"callingManagedThreadId",Convert.ToInt32(input["callingManagedThreadId"])},{"providerHealth","not_assessed"},{"queryOnlyMs",null},{"uiApplicationMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"workerQueueWaitMs",null}});
            }catch{} // An optional observer cannot replace native work or cleanup.
        }
        static string GraphDetailStage(string phase){switch(phase){case "allocation":return "creating the detail form and its owned controls";case "history_refresh":case "initial_refresh":return "reading history and preparing graph fields";case "workspace_route":return "asking the Workspace to admit the detail form";case "timer_start":return "starting the existing two-second UI refresh timer";case "cleanup":return "stopping the owned timer and releasing the detail form";default:return "checking whether detail work can proceed";}}
        static string ConfigSaveChoice(object raw,string choices,string fallback){var text=raw as string;return !String.IsNullOrEmpty(text) && Array.IndexOf(choices.Split('|'),text)>=0?text:fallback;}
        static string ConfigSaveError(object raw){
            var error=raw as Exception;if(error==null)return raw==null?"none":"other";
            while(error.InnerException!=null)error=error.InnerException;
            return error is OperationCanceledException?"cancelled":error is UnauthorizedAccessException?"access_denied":error is System.IO.IOException?"io":error is InvalidOperationException?"invalid_operation":"other";
        }
        public static void ConfigSaveBoundary(IDictionary raw,object operation,string transition){
            // This codec is also called from native file code via optional reflection.
            // Copy authored scalars only; the private receipt may own paths/errors.
            // Diagnostic failure cannot undo a commit or replace a functional error.
            try{
                if(raw==null || Array.IndexOf(new[]{"native_started","native_finished","document_started","document_finished"},transition)<0)return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                string operationId=null;
                if(operation!=null){var field=operation.GetType().GetField("Id");var prop=operation.GetType().GetProperty("Id");var value=field!=null?field.GetValue(operation):prop!=null?prop.GetValue(operation,null):null;if(Guid.TryParseExact(value as string,"N",out id))operationId=id.ToString("N");}
                bool document=transition.StartsWith("document_",StringComparison.Ordinal),finished=transition.EndsWith("_finished",StringComparison.Ordinal);
                string phase=ConfigSaveChoice(raw[document?"DocumentPhase":"Phase"],document?"|preparation|native|model|not_started|":"|not_started|path_validation|lock_wait|validation|encoding|temp_write|temp_verify|conflict_check|backup|replace|verification|cleanup|","unknown");
                string commit=ConfigSaveChoice(raw["Commit"],"|not_attempted|attempted|returned|","unknown"),verified=ConfigSaveChoice(raw["Verification"],"|not_verified|verified|","unknown"),backup=ConfigSaveChoice(raw["Backup"],"|not_attempted|copy_attempted|copy_returned|","unknown"),temp=ConfigSaveChoice(raw["Temp"],"|not_created|creation_attempted|write_returned|consumed_by_replace|delete_returned|absent_observed|retained_unknown|","unknown"),model=ConfigSaveChoice(raw["Model"],"|not_attempted|started|returned|","unknown");
                string primary=ConfigSaveError(raw["PrimaryFailure"]),cleanup=ConfigSaveError(raw["CleanupFailure"]),modelError=ConfigSaveError(raw["DocumentFailure"]);
                string error=document?modelError:primary;
                string outcome=!finished?"started":error=="cancelled"?"cancelled":error!="none" || cleanup!="none"?"failed":"returned";
                object started=raw[document?"DocumentStarted":"NativeStarted"],ended=raw[document?"DocumentEnded":"NativeEnded"],elapsed=raw[document?"DocumentElapsedMs":"NativeElapsedMs"];
                string startUtc=started is DateTime?((DateTime)started).ToUniversalTime().ToString("o"):null,endUtc=finished && ended is DateTime?((DateTime)ended).ToUniversalTime().ToString("o"):null;
                object duration=elapsed is double?SafeCleanupDuration((double)elapsed):null;
                var input=raw["Phases"] as IDictionary;var phases=new Dictionary<string,object>();
                foreach(string key in new[]{"path_validation","lock_wait","validation","encoding","temp_write","temp_verify","conflict_check","backup","replace","verification","cleanup","preparation","model"}){object value=input==null?null:input[key];phases[key]=value is double?SafeCleanupDuration((double)value):null;}
                if(finished && document && modelError!="none" && verified=="verified")ActionLog("ECC verified the config file write, but could not finish "+(phase=="model"?"rebuilding its editor model":"the later Save continuation")+". The write was not rolled back. Reload and compare the saved file before repeating Save.",true);
                if(finished && !document && cleanup!="none")ActionLog("ECC could not confirm temporary config cleanup. The private save receipt retains the path and cleanup error alongside the original outcome; no automatic rewrite or cleanup retry was attempted.",true);
                if(DebugLoggingEnabled){
                    var timing=new System.Text.StringBuilder();foreach(var pair in phases)if(pair.Value!=null)timing.Append(pair.Key).Append('=').Append(Convert.ToDouble(pair.Value).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)).Append("ms; ");
                    ActionLog("Config save: ECC is "+(document?"preparing config text and rebuilding the editor model on this calling thread (normally the config worker)":"waiting for file ownership, verifying a temporary file and replacing the config on this calling thread")+"; boundary="+transition+", outcome="+outcome+", phase="+phase+", thread="+Thread.CurrentThread.ManagedThreadId+". Replacement="+commit+", disk verification="+verified+", backup="+backup+", temporary path="+temp+", model call="+model+". Original="+primary+", cleanup="+cleanup+", document="+modelError+". Started UTC="+startUtc+", ended UTC="+endUtc+", elapsed="+(duration==null?"unmeasured":Convert.ToDouble(duration).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms")+". Measured phases: "+timing+"File lock wait is a separate phase; native elapsed includes that wait. UI application, deferred rendering, later disk changes and physical release remain unverified. Owner="+owner+", operation="+operationId+".",false,true);
                }
                if(!enabled)return;
                Event("config_save",new Dictionary<string,object>{{"ownerId",owner},{"operationId",operationId},{"transition",transition},{"outcome",outcome},{"phase",phase},{"commit",commit},{"diskVerification",verified},{"backup",backup},{"temporaryOwnership",temp},{"modelCall",model},{"primaryFailureType",primary},{"cleanupFailureType",cleanup},{"documentFailureType",modelError},{"startedAtUtc",startUtc},{"endedAtUtc",endUtc},{"elapsedMs",duration},{"phaseMs",phases},{"uiApplication","not_assessed"},{"deferredRendering","not_assessed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{}
        }
        static string FileBoundaryOperationId(object operation){
            if(operation==null)return null;
            var field=operation.GetType().GetField("Id");var prop=operation.GetType().GetProperty("Id");object value=field!=null?field.GetValue(operation):prop!=null?prop.GetValue(operation,null):null;Guid id;
            return Guid.TryParseExact(value as string,"N",out id)?id.ToString("N"):null;
        }
        static Dictionary<string,object> FileBoundaryPhases(IDictionary input,string[] names){
            var result=new Dictionary<string,object>();foreach(string name in names){object value=input==null?null:input[name];result[name]=value is double?SafeCleanupDuration((double)value):null;}return result;
        }
        static string FileBoundaryTiming(Dictionary<string,object> phases){
            var result=new System.Text.StringBuilder();foreach(var pair in phases)if(pair.Value!=null)result.Append(pair.Key).Append('=').Append(Convert.ToDouble(pair.Value).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)).Append("ms; ");return result.ToString();
        }
        public static void ConfigCreateBoundary(IDictionary raw,object operation,string transition){
            // The native receipt owns private paths/errors. Copy only authored
            // scalar facts; no profiles, filenames, hashes or exception messages.
            try{
                if(raw==null || (transition!="started" && transition!="finished"))return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                bool finished=transition=="finished";string primary=ConfigSaveError(raw["PrimaryFailure"]),cleanup=ConfigSaveError(raw["CleanupFailure"]);
                string outcome=!finished?"started":primary=="cancelled"?"cancelled":primary!="none" || cleanup!="none"?"failed":"result_ready";
                string phase=ConfigSaveChoice(raw["Phase"],"|not_started|path_validation|validation|encoding|temp_write|temp_verify|commit|verification|cleanup|","unknown"),commit=ConfigSaveChoice(raw["Commit"],"|not_attempted|attempted|returned|","unknown"),verified=ConfigSaveChoice(raw["Verification"],"|not_verified|verified|","unknown"),temp=ConfigSaveChoice(raw["Temp"],"|not_created|creation_attempted|write_returned|consumed_by_move|delete_returned|absent_observed|retained_unknown|","unknown");
                string started=raw["NativeStarted"] is DateTime?((DateTime)raw["NativeStarted"]).ToUniversalTime().ToString("o"):null,ended=finished && raw["NativeEnded"] is DateTime?((DateTime)raw["NativeEnded"]).ToUniversalTime().ToString("o"):null;
                object elapsed=raw["NativeElapsedMs"] is double?SafeCleanupDuration((double)raw["NativeElapsedMs"]):null;
                var phases=FileBoundaryPhases(raw["Phases"] as IDictionary,new[]{"path_validation","encoding","validation","temp_write","temp_verify","commit","verification","cleanup"});
                if(finished && cleanup!="none")ActionLog("ECC could not confirm temporary-file cleanup during profile creation. The original create or cancellation outcome is preserved separately; the path was not confirmed removed and no automatic retry was attempted.",true);
                if(finished && primary!="none" && verified=="verified")ActionLog("ECC verified the new profile file, but later creation work failed. The file was not rolled back; reload and compare it before repeating Create.",true);
                if(DebugLoggingEnabled)ActionLog("Profile file create: ECC is validating a new destination, writing and verifying a temporary file, then moving it without replacing an existing file on calling thread="+Thread.CurrentThread.ManagedThreadId+". Boundary="+transition+", outcome="+outcome+", phase="+phase+", move="+commit+", readback="+verified+", temporary path="+temp+", original="+primary+", cleanup="+cleanup+". Started UTC="+started+", ended UTC="+ended+", elapsedMs="+elapsed+". Measured phases: "+FileBoundaryTiming(phases)+"Cancellation checks remain before writing/commit. Result readiness is not caller delivery, UI application or physical release; operation queue wait is separate. Owner="+owner+".",false,true);
                if(!enabled)return;
                Event("config_create",new Dictionary<string,object>{{"ownerId",owner},{"operationId",FileBoundaryOperationId(operation)},{"transition",transition},{"outcome",outcome},{"phase",phase},{"commit",commit},{"diskVerification",verified},{"temporaryOwnership",temp},{"primaryFailureType",primary},{"cleanupFailureType",cleanup},{"startedAtUtc",started},{"endedAtUtc",ended},{"elapsedMs",elapsed},{"phaseMs",phases},{"uiApplication","not_assessed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{} // Optional evidence cannot replace file/cancellation errors.
        }
        public static void ProfileStageBoundary(IDictionary raw,object operation,string transition){
            try{
                if(raw==null || (transition!="started" && transition!="finished"))return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                string action=ConfigSaveChoice(raw["Action"],"|create|save|","unknown");if(action=="unknown")return;
                bool finished=transition=="finished",native=Object.Equals(raw["NativeAttempted"],true),ready=Object.Equals(raw["ResultReady"],true);
                string phase=ConfigSaveChoice(raw["Phase"],"|preparation|native|publication|","unknown"),primary=ConfigSaveError(raw["PrimaryFailure"]),file=ConfigSaveError(raw["CleanupFileFailure"]),directory=ConfigSaveError(raw["CleanupDirectoryFailure"]);
                string outcome=!finished?"started":primary=="cancelled"?"cancelled":primary!="none"?"failed":file!="none" || directory!="none"?"cleanup_failed":ready?"result_ready":"unknown";
                string fileCleanup=ConfigSaveChoice(raw["FileCleanup"],"|not_selected|checking|delete_returned|absent_observed|retained_unknown|","unknown"),directoryCleanup=ConfigSaveChoice(raw["DirectoryCleanup"],"|not_selected|checking|delete_returned|absent_observed|retained_unknown|","unknown");
                var receipt=raw["NativeReceipt"] as IDictionary;string nativeOwner=receipt==null?null:receipt["OwnerId"] as string;if(!Guid.TryParseExact(nativeOwner,"N",out id))nativeOwner=null;
                string commit=ConfigSaveChoice(receipt==null?null:receipt["Commit"],"|not_attempted|attempted|returned|","unknown"),verified=ConfigSaveChoice(receipt==null?null:receipt["Verification"],"|not_verified|verified|","unknown");
                string started=raw["Started"] is DateTime?((DateTime)raw["Started"]).ToUniversalTime().ToString("o"):null,ended=finished && raw["Ended"] is DateTime?((DateTime)raw["Ended"]).ToUniversalTime().ToString("o"):null;
                object elapsed=raw["ElapsedMs"] is double?SafeCleanupDuration((double)raw["ElapsedMs"]):null;
                var phases=FileBoundaryPhases(raw["Phases"] as IDictionary,new[]{"preparation","native","publication","cleanup_file","cleanup_directory"});
                if(finished && (file!="none" || directory!="none"))ActionLog("ECC could not finish profile staging cleanup. "+(verified=="verified"?"The profile file was already readback-verified; reload and compare it before repeating the action.":"File commit/verification remains separate; inspect the original failure before repeating the action.")+" File and directory cleanup were checked independently. Original and cleanup causes remain separate; unrelated stage contents were not recursively deleted.",true);
                if(DebugLoggingEnabled)ActionLog("Profile staging: ECC is preparing a checked profile "+action+" and independently cleaning this call's generated file and directory on calling thread="+Thread.CurrentThread.ManagedThreadId+" (normally the profile worker). Boundary="+transition+", outcome="+outcome+", phase="+phase+", native call attempted="+native+", commit="+commit+", readback="+verified+", result prepared="+ready+", stage file="+fileCleanup+", stage directory="+directoryCleanup+". Original="+primary+", file cleanup="+file+", directory cleanup="+directory+". Started UTC="+started+", ended UTC="+ended+", elapsedMs="+elapsed+". Measured phases: "+FileBoundaryTiming(phases)+"Native time includes its own file-lock wait where applicable; operation queue wait, UI application and physical release are not measured here. Cleanup cannot roll back a verified write and does not replay the action. Owner="+owner+", native owner="+nativeOwner+".",false,true);
                if(!enabled)return;
                Event("profile_staging",new Dictionary<string,object>{{"ownerId",owner},{"nativeOwnerId",nativeOwner},{"operationId",FileBoundaryOperationId(operation)},{"action",action},{"transition",transition},{"outcome",outcome},{"phase",phase},{"nativeCallAttempted",native},{"nativeCommit",commit},{"diskVerification",verified},{"resultPrepared",ready},{"stageFileCleanup",fileCleanup},{"stageDirectoryCleanup",directoryCleanup},{"primaryFailureType",primary},{"fileCleanupFailureType",file},{"directoryCleanupFailureType",directory},{"startedAtUtc",started},{"endedAtUtc",ended},{"elapsedMs",elapsed},{"phaseMs",phases},{"uiApplication","not_assessed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{} // Never replace an original error or replay an action.
        }
        public static void ProfileRepresentationBoundary(IDictionary raw,string transition){
            // Caller file writes are not final ProfileStore commits. Copy no
            // path, profile keys/values, JSON, diff text or original error text.
            try{
                if(raw==null || (transition!="started" && transition!="finished"))return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                bool finished=transition=="finished",attempted=Object.Equals(raw["WriteAttempted"],true),returned=Object.Equals(raw["WriteReturned"],true),ready=Object.Equals(raw["ResultReady"],true);
                string primary=ConfigSaveError(raw["PrimaryFailure"]),reporting=ConfigSaveError(raw["ReportingFailure"]),observer=ConfigSaveError(raw["ObserverFailure"]);
                string outcome=!finished?"started":primary=="cancelled"?"cancelled":primary!="none"?"failed":ready?"result_ready":"unknown";
                string phase=ConfigSaveChoice(raw["Phase"],"|validation|directory|serialization|write|result|","unknown"),write=returned?"call_returned":attempted?"attempted_unknown":"not_attempted";
                string started=raw["Started"] is DateTime?((DateTime)raw["Started"]).ToUniversalTime().ToString("o"):null,ended=finished && raw["Ended"] is DateTime?((DateTime)raw["Ended"]).ToUniversalTime().ToString("o"):null;
                object elapsed=raw["ElapsedMs"] is double?SafeCleanupDuration((double)raw["ElapsedMs"]):null;
                var phases=FileBoundaryPhases(raw["Phases"] as IDictionary,new[]{"validation","directory","serialization","write","result"});
                if(DebugLoggingEnabled)ActionLog("Profile representation: ECC is validating and normalizing the caller's profile, serializing its object shape and writing the requested UTF8 file on calling thread="+Thread.CurrentThread.ManagedThreadId+". Boundary="+transition+", outcome="+outcome+", phase="+phase+", write="+write+", result prepared="+ready+", original="+primary+", error reporting="+reporting+", optional observer="+observer+". Started UTC="+started+", ended UTC="+ended+", elapsedMs="+elapsed+". Measured phases: "+FileBoundaryTiming(phases)+"This may be a staging file. A returned write call is not readback verification, final store commit or UI application; an attempted failed write can have unknown partial effects. The caller owns the file and any cleanup. Owner="+owner+".",false,true);
                if(!enabled)return;
                Event("profile_representation",new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"outcome",outcome},{"phase",phase},{"writeObservation",write},{"inputNormalizationReturned",Object.Equals(raw["Normalized"],true)},{"resultPrepared",ready},{"primaryFailureType",primary},{"reportingFailureType",reporting},{"observerFailureType",observer},{"startedAtUtc",started},{"endedAtUtc",ended},{"elapsedMs",elapsed},{"phaseMs",phases},{"diskVerification","not_assessed"},{"finalStoreCommit","not_assessed"},{"uiApplication","not_assessed"},{"cleanupOwnership","caller_owned"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{}
        }
        public static void ProfileApplicationBoundary(IDictionary raw,string transition){
            try{
                if(raw==null || (transition!="started" && transition!="finished"))return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                string kind=ConfigSaveChoice(raw["Kind"],"|save|create|","unknown");if(kind=="unknown")return;
                string outcome=transition=="started"?"started":ConfigSaveChoice(raw["Outcome"],"|callback_returned|failed|refused|","unknown"),phase=ConfigSaveChoice(raw["Phase"],"|guards|merge|old_remove|disk_baseline|shared|editor_baseline|editor|profile_source|list|dashboard|status|newer_notice|","unknown"),editor=ConfigSaveChoice(raw["EditorChoice"],"|unassessed|same_revision|newer_edits_retained|different_editor|dirty_editor_retained|","unknown");
                var native=raw["NativeReceipt"] as IDictionary;string nativeOwner=native==null?null:native["OwnerId"] as string,stageOwner=raw["StageOwnerId"] as string;
                if(!Guid.TryParseExact(nativeOwner,"N",out id))nativeOwner=null;if(!Guid.TryParseExact(stageOwner,"N",out id))stageOwner=null;
                bool supplied=nativeOwner!=null && stageOwner!=null;
                string verified=supplied?ConfigSaveChoice(native["Verification"],"|verified|not_verified|","not_assessed"):"not_assessed";
                string primary=ConfigSaveError(raw["PrimaryFailure"]),observer=ConfigSaveError(raw["ObserverFailure"]);
                bool finished=transition=="finished";string started=raw["Started"] is DateTime?((DateTime)raw["Started"]).ToUniversalTime().ToString("o"):null,ended=finished && raw["Ended"] is DateTime?((DateTime)raw["Ended"]).ToUniversalTime().ToString("o"):null;
                object elapsed=raw["ElapsedMs"] is double?SafeCleanupDuration((double)raw["ElapsedMs"]):null;
                string[] names={"guards","merge","old_remove","disk_baseline","shared","editor_baseline","editor","profile_source","list","dashboard","status","newer_notice"};
                var phases=FileBoundaryPhases(raw["Phases"] as IDictionary,names);var attempted=new Dictionary<string,object>();var returned=new Dictionary<string,object>();
                foreach(string name in names){foreach(string role in new[]{"Attempted","Returned"}){var input=raw[role] as IDictionary;object flag=input==null?null:input.Contains(name)?input[name]:false;(role=="Attempted"?attempted:returned)[name]=flag is bool?flag:null;}}
                if(DebugLoggingEnabled)ActionLog("Profile result application: ECC is applying a "+kind+" result to shared profiles and the eligible editor, then rebuilding list/dashboard and publishing status on UI calling thread="+Thread.CurrentThread.ManagedThreadId+". Boundary="+transition+", outcome="+outcome+", phase="+phase+", editor decision="+editor+", newer dashboard settings retained="+Object.Equals(raw["NewerRetained"],true)+", shared publication attempted/returned="+attempted["shared"]+"/"+returned["shared"]+", editor build attempted/returned="+attempted["editor"]+"/"+returned["editor"]+", list/dashboard/status returned="+returned["list"]+"/"+returned["dashboard"]+"/"+returned["status"]+", original="+primary+", optional observer="+observer+". Supplied earlier disk receipt="+(supplied?verified:"unavailable")+"; this owner did not read disk or replay the save. Started UTC="+started+", ended UTC="+ended+", elapsedMs="+elapsed+". Measured call phases: "+FileBoundaryTiming(phases)+"A failed later callback can leave earlier shared/editor changes. Builder return does not prove deferred layout, native paint, current disk contents or physical release. Owner="+owner+", stage="+stageOwner+", native="+nativeOwner+".",false,true);
                if(!enabled)return;
                Event("profile_application",new Dictionary<string,object>{{"ownerId",owner},{"sourceStageOwnerId",stageOwner},{"sourceNativeOwnerId",nativeOwner},{"sourceContract",supplied?"supplied_stage_receipt":"no_valid_stage_receipt"},{"suppliedDiskVerification",verified},{"kind",kind},{"transition",transition},{"outcome",outcome},{"phase",phase},{"editorDecision",editor},{"newerDashboardSettingsRetained",Object.Equals(raw["NewerRetained"],true)},{"attempted",attempted},{"returned",returned},{"phaseMs",phases},{"primaryFailureType",primary},{"observerFailureType",observer},{"startedAtUtc",started},{"endedAtUtc",ended},{"elapsedMs",elapsed},{"currentDiskVerification","not_assessed"},{"nativePaint","not_assessed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{}
        }
        static string ProfileRefreshExplanation(string kind,string outcome,string admission,bool returnedOperation){
            switch(outcome){
                case "declined":return "The operator declined discarding unsaved edits; ECC did not capture or dispatch a refresh.";
                case "accepted":return "The dispatcher admitted worker tracking; the refresh has not yet been applied or completed.";
                case "refused":return returnedOperation?"The dispatcher refused new work and returned another operation reference; that reference is not newly admitted refresh work.":"The dispatcher refused new refresh work; existing profiles and edits were kept. Its normal operation notice owns the refusal detail.";
                case "rejected_editor_revision":return "Newer profile edits were detected before application; the prepared snapshot was refused and existing edits were kept.";
                case "rejected_membership":return "The profile set changed after capture; ECC refused the snapshot before changing the table.";
                case "worker_not_successful":return "The worker did not report success; ECC did not apply its snapshot.";
                case "owner_disposed":return "The native owner was disposed; ECC discarded the result without applying it. Busy-state cleanup belongs to the existing wrapper.";
                case "apply_failed":return "The application callback threw; its child outcome distinguishes stale refusal from partial application. The worker result remains separate.";
                case "callback_returned":return "The snapshot/application calls returned; deferred drawing, current disk contents and external notice delivery remain unverified.";
                case "failed":return kind=="request" && admission=="unknown_after_throw"?"The dispatcher call threw; admission remains unknown. A throw does not prove refusal or authorize replay.":"A refresh step failed. Earlier returned table/cache/UI changes can remain; no rollback or automatic replay was attempted.";
                default:return "This observation does not by itself confirm admission, completed application, notice delivery or release.";
            }
        }
        public static void ProfileRefreshBoundary(IDictionary raw,string transition){
            // Requested admission, delivered result and partial UI application
            // are independent owners. Do not copy catalog/profile keys or data,
            // operator answers, paths, notice text or original exceptions.
            try{
                if(raw==null || (transition!="started" && transition!="finished"))return;
                Guid id;string owner=raw["OwnerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return;
                string kind=ConfigSaveChoice(raw["Kind"],"|request|result|application|","unknown");if(kind=="unknown")return;
                string outcome=transition=="started"?"started":ConfigSaveChoice(raw["Outcome"],"|declined|accepted|refused|request_returned|failed|callback_returned|worker_not_successful|apply_failed|owner_disposed|rejected_editor_revision|rejected_membership|","unknown");
                string phase=ConfigSaveChoice(raw["Phase"],"|guards|confirmation|capture|dispatch|result|apply|launch_catalog|remove|merge|catalog_sources|list|editor|dashboard|dirty|status|notice_format|notice_send|","unknown"),admission=ConfigSaveChoice(raw["Admission"],"|not_attempted|accepted|refused|unknown_after_throw|unknown|","not_assessed"),worker=ConfigSaveChoice(raw["WorkerState"],"|Succeeded|Failed|Cancelled|Completed|","not_assessed"),editor=ConfigSaveChoice(raw["EditorChoice"],"|not_assessed|selected_present|selection_cleared|","not_assessed");
                var ids=new Dictionary<string,object>();foreach(string key in new[]{"RequestOwnerId","ParentResultOwnerId","ApplicationOwnerId","SourceOperationId","ReturnedOperationId"}){string value=raw[key] as string;ids[Char.ToLowerInvariant(key[0])+key.Substring(1)]=Guid.TryParseExact(value,"N",out id)?value:null;}
                var counts=new Dictionary<string,object>();var input=raw["Counts"] as IDictionary;
                foreach(string key in new[]{"before_profiles","input_profiles","after_profiles","captured_profiles","remove_attempted","remove_returned","running_retained","merge_attempted","merge_returned","shared_attempted","shared_returned","baseline_attempted","baseline_returned","newer_retained"}){object value=input==null?null:input[key];counts[key]=(value is int || value is long) && Convert.ToInt64(value)>=0?value:null;}
                var flags=new Dictionary<string,object>();input=raw["Flags"] as IDictionary;
                foreach(string key in new[]{"guards_attempted","guards_returned","launch_catalog_attempted","launch_catalog_returned","catalog_sources_attempted","catalog_sources_returned","list_attempted","list_returned","editor_attempted","editor_returned","dashboard_attempted","dashboard_returned","dirty_attempted","dirty_returned","newer_dirty","status_attempted","status_returned","notice_format_attempted","notice_format_returned","notice_send_attempted","notice_send_returned","apply_attempted","apply_returned"}){object value=input==null?null:input.Contains(key)?input[key]:false;flags[key]=value is bool?value:null;}
                var phases=FileBoundaryPhases(raw["Phases"] as IDictionary,new[]{"guards","confirmation","capture","dispatch","apply","launch_catalog","remove","merge","catalog_sources","list","editor","dashboard","dirty","status","notice_format","notice_send"});
                string primary=ConfigSaveError(raw["PrimaryFailure"]),observer=ConfigSaveError(raw["ObserverFailure"]),application=ConfigSaveChoice(raw["ApplicationOutcome"],"|callback_returned|failed|rejected_editor_revision|rejected_membership|","not_assessed");
                bool finished=transition=="finished";string started=raw["Started"] is DateTime?((DateTime)raw["Started"]).ToUniversalTime().ToString("o"):null,ended=finished && raw["Ended"] is DateTime?((DateTime)raw["Ended"]).ToUniversalTime().ToString("o"):null,workerFinished=raw["WorkerFinished"] is DateTime?((DateTime)raw["WorkerFinished"]).ToUniversalTime().ToString("o"):null;
                object elapsed=raw["ElapsedMs"] is double?SafeCleanupDuration((double)raw["ElapsedMs"]):null;
                string purpose=kind=="request"?"checking the dirty-editor confirmation, capturing the merge baseline and requesting profile refresh":kind=="result"?"observing a delivered or disposed-owner refresh result before applying its snapshot":"checking stale revisions, retaining running owners and merging the prepared snapshot before rebuilding the profile UI";
                if(DebugLoggingEnabled)ActionLog("Profile refresh: ECC is "+purpose+" on UI calling thread="+Thread.CurrentThread.ManagedThreadId+". "+ProfileRefreshExplanation(kind,outcome,admission,ids["returnedOperationId"]!=null)+" Boundary="+transition+", owner kind="+kind+", outcome="+outcome+", phase="+phase+", admission="+admission+", observed worker="+worker+", child application="+application+", editor="+editor+", original="+primary+", optional observer="+observer+". Removal calls attempted/returned="+counts["remove_attempted"]+"/"+counts["remove_returned"]+", running entries retained="+counts["running_retained"]+", merges returned="+counts["merge_returned"]+", shared/baseline publications returned="+counts["shared_returned"]+"/"+counts["baseline_returned"]+", newer settings retained="+counts["newer_retained"]+". List/editor/dashboard/status returned="+flags["list_returned"]+"/"+flags["editor_returned"]+"/"+flags["dashboard_returned"]+"/"+flags["status_returned"]+", notice format/send-call returned="+flags["notice_format_returned"]+"/"+flags["notice_send_returned"]+". Started UTC="+started+", ended UTC="+ended+", elapsedMs="+elapsed+". Measured call phases: "+FileBoundaryTiming(phases)+"Confirmation time includes operator wait; durations are wall-clock call time, not CPU. Request admission is not completed refresh. Earlier table/cache changes can remain after later failure; notice-call return is not external delivery. Worker/dispatcher queue wait, deferred layout/native paint/current disk and physical release remain unmeasured. Owner="+owner+", request="+ids["requestOwnerId"]+", admitted/result operation="+ids["sourceOperationId"]+", returned operation="+ids["returnedOperationId"]+".",false,true);
                if(!enabled)return;
                Event("profile_refresh",new Dictionary<string,object>{{"ownerId",owner},{"kind",kind},{"transition",transition},{"outcome",outcome},{"phase",phase},{"admission",admission},{"workerOutcome",worker},{"workerFinishedAtUtc",workerFinished},{"applicationOutcome",application},{"editorDecision",editor},{"links",ids},{"counts",counts},{"flags",flags},{"phaseMs",phases},{"primaryFailureType",primary},{"observerFailureType",observer},{"dispatchAttempted",raw["DispatchAttempted"] is bool?raw["DispatchAttempted"]:null},{"dispatchCallReturned",raw["DispatchReturned"] is bool?raw["DispatchReturned"]:null},{"startedAtUtc",started},{"endedAtUtc",ended},{"elapsedMs",elapsed},{"workerQueueWaitMs",null},{"dispatcherWaitMs",null},{"nativePaintMs",null},{"currentDiskVerification","not_assessed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId}});
            }catch{} // Optional observation never changes request/apply/error flow.
        }
        public static void ConfigRenderLifetime(string owner,string request,string generated,string operation,string transition,string outcome,string provenance,string admission,string primary,string cleanup,DateTime started,DateTime ended,IDictionary input,IDictionary inputPhases) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(!Guid.TryParseExact(request,"N",out id))request=null;if(!Guid.TryParseExact(generated,"N",out id))generated=null;if(!Guid.TryParseExact(operation,"N",out id))operation=null;
            if(transition!="prepared" && transition!="terminal" && transition!="layout_returned" && transition!="retirement_confirmed" && transition!="worker_terminal" && transition!="worker_discarded")return;
            if(outcome!="pending" && outcome!="acknowledged" && outcome!="failed" && outcome!="cancelled" && outcome!="discarded" && outcome!="superseded" && outcome!="detached" && outcome!="closed")return;
            if(provenance!="prepared" && provenance!="first_observed_batch")return;
            if(admission!="unknown" && admission!="not_attempted" && admission!="accepted" && admission!="refused")return;
            try{var metrics=new Dictionary<string,object>();
                foreach(string key in new[]{"elapsed","preparedElapsed","execution","other","afterTerminal"})metrics[key]=input!=null&&input.Contains(key)&&input[key]!=null?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                foreach(string key in new[]{"batches","requested","attempted","returned","retired"}){object value=null;if(input!=null&&input.Contains(key)&&(input[key] is int||input[key] is long)){long n=Convert.ToInt64(input[key]);if(n>=0)value=n;}metrics[key]=value;}
                foreach(string key in new[]{"layout","done","closed","error","attached"})metrics[key]=input!=null&&input.Contains(key)&&input[key] is bool?input[key]:null;
                string worker="not_assessed",delivery="not_assessed";object finished=null;
                if(input!=null){string state=input["workerState"] as string;if(state=="Succeeded"||state=="Failed"||state=="Cancelled"||state=="Completed")worker=state;string receipt=input["workerDelivery"] as string;if(receipt=="observer_received"||receipt=="owner_disposed")delivery=receipt;if(input["workerFinished"] is DateTime)finished=((DateTime)input["workerFinished"]).ToUniversalTime().ToString("o");}
                var phases=new Dictionary<string,object>();foreach(string key in new[]{"setup","rows","report","scroll","focus","status","progress","controls","release","recovery"})phases[key]=inputPhases!=null&&inputPhases.Contains(key)&&inputPhases[key]!=null?SafeCleanupDuration(Convert.ToDouble(inputPhases[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                Event("config_render_lifetime",new Dictionary<string,object>{{"ownerId",owner},{"requestOwnerId",request},{"generatedOwnerId",generated},{"returnedOperationId",operation},{"transition",transition},{"uiOutcome",outcome},{"startProvenance",provenance},{"trackingAdmission",admission},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"observedAtUtc",ended.ToUniversalTime().ToString("o")},{"metrics",metrics},{"cumulativePhaseMs",phases},{"workerOutcome",worker},{"workerReceiptDelivery",delivery},{"workerFinishedAtUtc",finished},{"workerQueueWaitMs",null},{"workerExecutionMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"diskVerification","not_assessed"},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigViewRequest(string owner,string parentOwner,string operation,string kind,string outcome,string admission,string phase,string primary,string observer,DateTime started,DateTime ended,double duration,IDictionary input,bool prepared,bool attached,bool dispatch,bool returned,bool applied,int mask,long suppressed,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(!Guid.TryParseExact(parentOwner,"N",out id))parentOwner=null;if(!Guid.TryParseExact(operation,"N",out id))operation=null;
            if(kind!="render" && kind!="filter_request" && kind!="filter_result")return;
            if(outcome!="returned" && outcome!="accepted" && outcome!="refused" && outcome!="threw" && outcome!="closed" && outcome!="blocked" && outcome!="fallback" && outcome!="stale")return;
            if(admission!="not_attempted" && admission!="unknown" && admission!="accepted" && admission!="refused")return;
            if(phase!="guards" && phase!="cancel" && phase!="prepare" && phase!="dispatch" && phase!="tracking" && phase!="notice" && phase!="result_apply" && phase!="display_call")return;
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"guards","cancel","prepare","dispatch","tracking","notice","result_apply","display_call"})phases[key]=input!=null&&input.Contains(key)&&input[key]!=null?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                Event("config_view_request",new Dictionary<string,object>{{"ownerId",owner},{"requestParentId",parentOwner},{"returnedOperationId",operation},{"kind",kind},{"outcome",outcome},{"trackingAdmission",admission},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"observerFailureType",DisplayRefreshErrorKind(observer)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"renderPrepared",prepared},{"operationAttached",attached},{"dispatchAttempted",dispatch},{"dispatchCallReturned",returned},{"filterResultApplied",applied},{"blockMask",mask>=-1&&mask<=15?(object)mask:null},{"suppressedBlockedRequests",suppressed>=0?(object)suppressed:null},{"renderCompletion","not_assessed"},{"diskVerification","not_assessed"},{"physicalRelease","not_verified"},{"queueWaitMs",null},{"workerExecutionMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigApplication(string owner,string kind,string outcome,string phase,string primary,string cleanup,string observer,DateTime started,DateTime ended,double duration,IDictionary input,IDictionary flags,bool preserve,string noticeOwner,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(noticeOwner!="this_boundary" && noticeOwner!="save_result" && noticeOwner!="completion")noticeOwner="unknown";
            if(kind!="document" && kind!="save_result")return;if(outcome!="returned" && outcome!="failed")return;
            if(phase!="content" && phase!="view" && phase!="applying_release" && phase!="dirty" && phase!="restore" && phase!="display" && phase!="document" && phase!="status" && phase!="tooltip")return;
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"content","view","applying_release","dirty","restore","display","document","status","tooltip"})phases[key]=input!=null&&input.Contains(key)&&input[key]!=null?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                var progress=new Dictionary<string,object>();foreach(string key in new[]{"modelAssigned","valuesReplaced","originalAssigned","editorTextSet","rawVersionAdvanced","pathStepReturned","hashStepReturned","encodingStepReturned","viewStateReturned","applyingReleased","dirtyCallReturned","restoreCallReturned","displayCallReturned","documentCallReturned","statusCallReturned","tooltipCallReturned"})progress[key]=flags!=null&&flags.Contains(key)&&flags[key] is bool?flags[key]:null;
                Event("config_application",new Dictionary<string,object>{{"ownerId",owner},{"kind",kind},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"observerFailureType",DisplayRefreshErrorKind(observer)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"progress",progress},{"preserveViewRequested",preserve},{"normalFailureNoticeOwner",noticeOwner},{"workerOutcome",kind=="save_result"?"reported_success":"not_assessed_by_this_owner"},{"diskVerification","not_assessed"},{"displayAdmission","not_assessed"},{"deferredRendering","not_assessed"},{"statusVisibility","not_verified"},{"tooltipVisibility","not_verified"},{"queueWaitMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigCompletion(string owner,string operation,string action,string worker,string outcome,string primary,string cleanup,string status,string observer,DateTime started,DateTime ended,double duration,IDictionary input,bool after,bool retired,bool other,bool saving,bool switching,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id)||!Guid.TryParseExact(operation,"N",out id))return;
            if(action!="Save" && action!="Parse" && action!="Serialize" && action!="Load" && action!="List" && action!="Roots" && action!="Filter")return;
            if(worker!="Succeeded" && worker!="Failed" && worker!="Cancelled")worker="unknown";
            if(outcome!="closed" && outcome!="file_stale" && outcome!="superseded" && outcome!="unowned" && outcome!="no_after" && outcome!="after_returned" && outcome!="cancelled" && outcome!="worker_failed" && outcome!="apply_failed" && outcome!="fallback_failed" && outcome!="status_failed" && outcome!="cleanup_failed" && outcome!="observer_failed")return;
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"guards","apply","fallback","status","bookkeeping","controls"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                Event("config_completion",new Dictionary<string,object>{{"ownerId",owner},{"operationId",operation},{"action",action},{"workerState",worker},{"uiOutcome",outcome},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"statusFailureType",DisplayRefreshErrorKind(status)},{"observerFailureType",DisplayRefreshErrorKind(observer)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"afterCallbackReturned",after},{"matchingRequestRetired",retired},{"otherOwnerRetained",other},{"saving",saving},{"switching",switching},{"savePersistence","not_assessed"},{"deferredRendering","not_assessed"},{"physicalRelease","not_verified"},{"queueWaitMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigAdmission(string owner,string action,string outcome,string phase,string primary,string observer,DateTime started,DateTime ended,double duration,IDictionary input,IDictionary receipt,bool saving,bool switching,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(action!="Save" && action!="Parse" && action!="Serialize" && action!="Load" && action!="List" && action!="Roots" && action!="Filter")return;
            if(outcome!="capture_failed" && outcome!="accepted" && outcome!="accepted_ui_failed" && outcome!="accepted_superseded" && outcome!="not_admitted" && outcome!="refused" && outcome!="unknown")return;
            if(phase!="payload" && phase!="replace_cancel" && phase!="dispatch" && phase!="tracking" && phase!="status" && phase!="controls" && phase!="recovery")return;
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"payload","replace_cancel","dispatch","tracking","status","controls","recovery"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                var known=new Dictionary<string,object>();foreach(string key in new[]{"WrapperEntered","ManagerEntered","DecisionKnown","Accepted","CallbackRegistered"})known[key]=receipt!=null&&receipt.Contains(key)&&receipt[key] is bool?receipt[key]:null;
                Event("config_admission",new Dictionary<string,object>{{"ownerId",owner},{"action",action},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"observerFailureType",DisplayRefreshErrorKind(observer)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"admission",known},{"saving",saving},{"switching",switching},{"workerCompletion","not_assessed"},{"savePersistence","not_assessed"},{"uiApplication","not_assessed"},{"queueWaitMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigConstruction(string owner,string outcome,string phase,string primary,string cleanupFailure,string cleanupCall,DateTime started,DateTime ended,double duration,IDictionary input,bool owned,bool reused,bool registered,bool themed,bool handoff,object disposed,object scopeRetained,bool globalRetained,string cleanup,string scopeId,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(outcome!="failed" && outcome!="constructed_handoff_returned" && outcome!="reused_handoff_returned")return;
            if(phase!="preparation" && phase!="reuse" && phase!="allocation" && phase!="registration" && phase!="theme" && phase!="controls" && phase!="handoff" && phase!="cleanup")return;
            if(cleanup!="not_needed" && cleanup!="borrowed_not_owned" && cleanup!="scope_cleanup_returned" && cleanup!="scope_retained" && cleanup!="unscoped_dispose_returned" && cleanup!="global_retained" && cleanup!="unverified" && cleanup!="no_returned_owner")return;
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"preparation","reuse","allocation","registration","theme","controls","handoff","cleanup"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):null;
                Event("config_construction",new Dictionary<string,object>{{"ownerId",owner},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanupFailure)},{"cleanupCallFailureType",DisplayRefreshErrorKind(cleanupCall)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"returnedFormOwned",owned},{"reusedBorrowedForm",reused},{"scopeRegistrationReturned",registered},{"themeReturned",themed},{"handoffReturned",handoff},{"managedDisposedObserved",disposed is bool?disposed:null},{"popupScopeRetained",scopeRetained is bool?scopeRetained:null},{"globalGuiOwnerRetained",globalRetained},{"cleanupDisposition",cleanup},
                    {"scopeId",Guid.TryParseExact(scopeId??"","N",out id)?scopeId:null},{"workspaceAcceptance","not_assessed"},{"nativePresentation","not_verified"},{"physicalRelease","not_verified"},{"queueWaitMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigClose(string owner,string transition,string outcome,string original,string first,string currentFailure,DateTime started,DateTime ended,double duration,double cumulative,double total,IDictionary phases,IDictionary progress,IDictionary errors,IDictionary counts,int retirementCount,bool formDisposed,long attempts,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(transition!="retained" && transition!="summary" && transition!="recovered" && transition!="managed_cleanup_returned")return;
            if(outcome!="retained" && outcome!="managed_cleanup_returned")return;
            try{var phaseData=new Dictionary<string,object>();var returned=new Dictionary<string,object>();var failures=new Dictionary<string,object>();
                foreach(string role in new[]{"channels","cancel","timer_stop","timer_dispose","layout","file_list","partial","retirement","rows","tooltip","state","registry"}){
                    phaseData[role]=phases!=null&&phases.Contains(role)?SafeCleanupDuration(Convert.ToDouble(phases[role],System.Globalization.CultureInfo.InvariantCulture)):(object)null;
                    returned[role]=progress!=null&&progress.Contains(role)?(object)Convert.ToBoolean(progress[role]):null;failures[role]=DisplayRefreshErrorKind(errors==null?null:errors[role] as string);
                }
                var safeCounts=new Dictionary<string,object>();foreach(string key in new[]{"knownOperations","cancelAttempted","cancelReturned","cancelAdmitted","cancelObserved","cancelRefused","timerStopAttempted","timerStopReturned","timerDisposeAttempted","timerDisposeReturned","rowsObservedDisposed","channelsObservedClosed"})safeCounts[key]=counts!=null&&counts.Contains(key)?(object)Math.Max(0L,Convert.ToInt64(counts[key])):null;
                Event("config_close",new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"outcome",outcome},{"originalRenderFailureType",DisplayRefreshErrorKind(original)},{"firstCloseFailureType",DisplayRefreshErrorKind(first)},{"currentCloseFailureType",DisplayRefreshErrorKind(currentFailure)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"cumulativeExecutionMs",SafeCleanupDuration(cumulative)},{"totalElapsedMs",SafeCleanupDuration(total)},{"phaseMs",phaseData},{"returnedStages",returned},{"stageFailureTypes",failures},{"counts",safeCounts},{"retirementCount",Math.Max(0,retirementCount)},{"formDisposedObserved",formDisposed},{"attempts",Math.Max(0,attempts)},
                    {"workerTermination","not_verified"},{"physicalRelease","not_verified"},{"popupRegistryRemoval","not_assessed"},{"queueWaitMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigPartialRow(string owner,string transition,string outcome,string phase,string primary,string layout,string cleanup,DateTime started,DateTime ended,double duration,double childMs,double rowMs,int queued,int adopted,int detached,bool rowHeld,bool childHeld,bool layoutPending,int retirementCount,long failures,long recoveries,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(transition!="retained" && transition!="summary" && transition!="deferred" && transition!="queued" && transition!="handoff_returned")return;
            if(outcome!="retained" && outcome!="deferred" && outcome!="queued")return;
            if(phase!="child" && phase!="row" && phase!="layout")return;
            // Fixed ownership boundaries only. No controls, configuration entry
            // identities, paths, private messages or mutable argument dictionaries.
            try{Event("config_partial_row",new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"outcome",outcome},{"phase",phase},
                {"primaryFailureType",DisplayRefreshErrorKind(primary)},{"layoutFailureType",DisplayRefreshErrorKind(layout)},{"handoffFailureType",DisplayRefreshErrorKind(cleanup)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"childMs",SafeCleanupDuration(childMs)},{"rowMs",SafeCleanupDuration(rowMs)},
                {"queuedReferences",Math.Max(0,queued)},{"alreadyOwnedReferences",Math.Max(0,adopted)},{"confirmedDetachCalls",Math.Max(0,detached)},{"rowHeld",rowHeld},{"childHeld",childHeld},{"layoutPending",layoutPending},{"retirementCount",Math.Max(0,retirementCount)},
                {"failedAttempts",Math.Max(0,failures)},{"recoveries",Math.Max(0,recoveries)},{"failedDisplayCompletion","not_implied"},{"managedDisposal","not_assessed"},{"physicalRelease","not_verified"},{"queueWaitMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigGenerated(string owner,string action,string transition,string outcome,string phase,string primary,string cleanup,string notice,DateTime started,DateTime ended,double duration,IDictionary input,int requested,int attempted,int returned,bool pending,bool acknowledged,bool closed,long failures,long releases,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(action!="batch" && action!="release_retry")return;
            if(transition!="failed" && transition!="summary" && transition!="release_returned" && transition!="acknowledged" && transition!="cancelled" && transition!="discarded" && transition!="slow")return;
            if(outcome!="batch_returned" && outcome!="failed" && outcome!="retained" && outcome!="release_returned" && outcome!="acknowledged" && outcome!="cancelled" && outcome!="discarded")return;
            if(phase!="state" && phase!="setup" && phase!="rows" && phase!="report" && phase!="scroll" && phase!="focus" && phase!="status" && phase!="progress" && phase!="controls" && phase!="release" && phase!="acknowledge")return;
            // Fixed phase names/counts only; configuration entries and errors
            // stay private. Managed finalization is not physical paint/release.
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"setup","rows","report","scroll","focus","status","progress","controls","release","recovery"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):(object)0.0;
                Event("config_generated",new Dictionary<string,object>{{"ownerId",owner},{"action",action},{"transition",transition},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"noticeFailureType",DisplayRefreshErrorKind(notice)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"requestedRows",Math.Max(0,requested)},{"attemptedRows",Math.Max(0,attempted)},{"returnedRowInsertExpressions",Math.Max(0,returned)},
                    {"layoutPending",pending},{"managedAcknowledgement",acknowledged},{"channelClosed",closed},{"failedAttempts",Math.Max(0,failures)},{"releasedRetries",Math.Max(0,releases)},{"workerQueueWaitMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"workerAdmission","not_assessed"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ConfigRetirement(string owner,string action,string transition,IDictionary input) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id)||input==null)return;
            if(action!="timer" && action!="closing")return;
            if(transition!="failed" && transition!="summary" && transition!="managed_disposal_confirmed" && transition!="slow")return;
            // Only fixed roles/counts cross the diagnostic boundary. Managed
            // disposal does not prove native handles or physical memory release.
            try{var data=new Dictionary<string,object>{{"ownerId",owner},{"action",action},{"transition",transition},
                {"failureType",DisplayRefreshErrorKind(input["failure"] as string)},{"noticeFailureType",DisplayRefreshErrorKind(input["noticeFailure"] as string)},
                {"startedAtUtc",((DateTime)input["started"]).ToUniversalTime().ToString("o")},{"endedAtUtc",((DateTime)input["ended"]).ToUniversalTime().ToString("o")},
                {"blocked",Convert.ToBoolean(input["blocked"])},{"callingManagedThreadId",Convert.ToInt32(input["thread"])},{"parentId",CurrentId},
                {"queueWaitMs",null},{"layoutMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"failedDisplayCompletion","not_implied"}};
                foreach(string key in new[]{"execution","disposal","handoff"})data[key+"Ms"]=SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture));
                foreach(string key in new[]{"queued","attempted","returned","confirmed","dequeued","remaining","failures","recoveries"})data[key]=Math.Max(0L,Convert.ToInt64(input[key]));
                Event("config_retirement",data);
            }catch{}
        }
        public static void ConfigFileList(string owner,string action,string transition,string outcome,string phase,string primary,string cleanup,string notice,DateTime started,DateTime ended,double duration,IDictionary input,int requested,int attempted,int returned,bool pending,bool done,bool closed,long failures,long releases,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(action!="batch" && action!="release_retry")return;
            if(transition!="failed" && transition!="summary" && transition!="release_returned" && transition!="acknowledged" && transition!="closed" && transition!="cancelled" && transition!="superseded" && transition!="slow")return;
            if(outcome!="batch_returned" && outcome!="failed" && outcome!="retained" && outcome!="release_returned" && outcome!="acknowledged" && outcome!="closed" && outcome!="cancelled" && outcome!="superseded")return;
            if(phase!="setup" && phase!="insert" && phase!="progress" && phase!="status" && phase!="controls" && phase!="release" && phase!="acknowledge" && phase!="cancellation")return;
            // No filename/configuration/path/exception payload crosses here.
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"setup","insert","progress","status","controls","release","recovery"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):(object)0.0;
                Event("config_file_list",new Dictionary<string,object>{{"ownerId",owner},{"action",action},{"transition",transition},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"noticeFailureType",DisplayRefreshErrorKind(notice)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"requestedItems",Math.Max(0,requested)},{"attemptedInserts",Math.Max(0,attempted)},{"returnedInserts",Math.Max(0,returned)},
                    {"updatePending",pending},{"managedAcknowledgement",done},{"channelClosed",closed},{"failedAttempts",Math.Max(0,failures)},{"releasedRetries",Math.Max(0,releases)},{"workerQueueWaitMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"workerAdmission","not_assessed"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void HytaleModRender(string owner,string action,string transition,string outcome,string phase,string primary,string cleanup,string recovery,DateTime started,DateTime ended,double duration,IDictionary input,int requested,int attempted,int returned,bool pending,bool acknowledged,bool closed,long failures,long releases,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(action!="batch" && action!="release_retry")return;
            if(transition!="failed" && transition!="summary" && transition!="release_returned" && transition!="acknowledged" && transition!="closed" && transition!="superseded" && transition!="slow")return;
            if(outcome!="batch_returned" && outcome!="failed" && outcome!="retained" && outcome!="release_returned" && outcome!="acknowledged" && outcome!="closed" && outcome!="superseded")return;
            if(phase!="setup" && phase!="rows" && phase!="progress" && phase!="controls" && phase!="selection" && phase!="release" && phase!="acknowledge")return;
            // Fixed counts/roles only; no mod rows, names, paths or error text.
            try{var phases=new Dictionary<string,object>();foreach(string key in new[]{"setup","rows","progress","controls","selection","release","recovery"})phases[key]=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):(object)0.0;
                Event("hytale_mod_render",new Dictionary<string,object>{{"ownerId",owner},{"action",action},{"transition",transition},{"outcome",outcome},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"recoveryFailureType",DisplayRefreshErrorKind(recovery)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"requestedRows",Math.Max(0,requested)},{"attemptedRows",Math.Max(0,attempted)},{"returnedRowExpressions",Math.Max(0,returned)},
                    {"updatePending",pending},{"managedAcknowledgement",acknowledged},{"channelClosed",closed},{"failedAttempts",Math.Max(0,failures)},{"releasedRetries",Math.Max(0,releases)},{"workerQueueWaitMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"workerAdmission","not_assessed"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void HytaleLayout(string owner,string transition,string phase,string primary,string cleanup,string resumeFailure,string scrollFailure,DateTime started,DateTime ended,double duration,IDictionary input,bool resumePending,bool scrollPending,long failures,long recoveries,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(transition!="failed" && transition!="summary" && transition!="returned_after_failure" && transition!="slow")return;
            if(phase!="initialization" && phase!="retained_release" && phase!="setup" && phase!="body" && phase!="resume" && phase!="scroll" && phase!="complete")return;
            // Existing manager surface only. Pending does not claim a leaked
            // native suspension; a returned call is not physical paint/release.
            try{var phases=new Dictionary<string,object>();double measured=0;
                foreach(string key in new[]{"setup","body","resume","scroll","retry_resume","retry_scroll"}){object value=input!=null&&input.Contains(key)?SafeCleanupDuration(Convert.ToDouble(input[key],System.Globalization.CultureInfo.InvariantCulture)):(object)0.0;phases[key]=value;if(value!=null)measured+=(double)value;}
                Event("hytale_layout",new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"phase",phase},{"primaryFailureType",DisplayRefreshErrorKind(primary)},{"cleanupFailureType",DisplayRefreshErrorKind(cleanup)},{"resumeFailureType",DisplayRefreshErrorKind(resumeFailure)},{"scrollFailureType",DisplayRefreshErrorKind(scrollFailure)},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},{"phaseMs",phases},{"otherMs",SafeCleanupDuration(duration)==null?null:(object)Math.Max(0.0,(double)SafeCleanupDuration(duration)-measured)},
                    {"resumePending",resumePending},{"scrollPending",scrollPending},{"failedAttempts",Math.Max(0,failures)},{"returnedAfterFailure",Math.Max(0,recoveries)},
                    {"workerQueueWaitMs",null},{"nativePaintMs",null},{"physicalRelease","not_verified"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void SemanticParse(string owner,string worker,string episode,string transition,string failure,DateTime started,DateTime ended,double duration,long failures,long cancellations,long returns,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id)||!Guid.TryParseExact(worker,"N",out id))return;
            if(!String.IsNullOrEmpty(episode)&&!Guid.TryParseExact(episode,"N",out id))return;
            if(transition!="failed" && transition!="summary" && transition!="returned_after_failure" && transition!="slow")return;
            // Return does not establish a recognized record or applied state.
            // Never copy player/profile/line/source/session/error payloads.
            try{Event("semantic_parse",new Dictionary<string,object>{{"ownerId",owner},{"workerOwnerId",worker},{"episodeId",episode},{"transition",transition},{"failureType",DisplayRefreshErrorKind(failure)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},
                {"observedFailures",Math.Max(0,failures)},{"cancelledEntries",Math.Max(0,cancellations)},{"returnsAfterFailure",Math.Max(0,returns)},
                {"semanticMatch","not_assessed"},{"stateApplication","not_verified"},{"partialStateChanges","possible"},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"cleanupMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void DashboardPreparation(string owner,string worker,string kind,string transition,string failure,DateTime started,DateTime ended,double duration,bool reused,long attempts,long returned,long failures,long cancellations,long recoveries,long reuseCount,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id)||!Guid.TryParse(worker,out id))return;
            if(kind!="health" && kind!="timer")return;
            if(transition!="returned" && transition!="failed" && transition!="summary" && transition!="recovered" && transition!="slow")return;
            // The span measures producer formatting, not later stale validation,
            // publication, consumer acceptance, physical display or provider health.
            try{Event("dashboard_preparation",new Dictionary<string,object>{{"ownerId",owner},{"workerOwnerId",worker},{"kind",kind},{"transition",transition},{"failureType",DisplayRefreshErrorKind(failure)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"preparationMs",SafeCleanupDuration(duration)},{"planReused",kind=="timer"?(object)reused:null},
                {"attempts",Math.Max(0,attempts)},{"returnedPreparations",Math.Max(0,returned)},{"failedPreparations",Math.Max(0,failures)},{"cancelledPreparations",Math.Max(0,cancellations)},{"recoveries",Math.Max(0,recoveries)},{"reusedPlanVisits",Math.Max(0,reuseCount)},
                {"publication","not_assessed"},{"consumerAcceptance","not_assessed"},{"providerHealth","not_assessed"},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"cleanupMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void DashboardCardPhase(string owner,string phase,string transition,string failure,string lastFailure,DateTime started,DateTime ended,double duration,long attempts,long returned,long failures,long cancellations,long recoveries,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(phase!="state" && phase!="labels" && phase!="tooltips" && phase!="buttons" && phase!="timers")return;
            if(transition!="failed" && transition!="summary" && transition!="recovered" && transition!="slow")return;
            // Fixed roles and scalar boundaries only. Setters can return without
            // applying (null/disposed controls); partial mutation can precede a
            // throw. UI execution is not physical layout/presentation evidence.
            try{Event("dashboard_card_phase",new Dictionary<string,object>{{"ownerId",owner},{"phase",phase},{"transition",transition},{"failureType",DisplayRefreshErrorKind(failure)},{"lastFailureType",DisplayRefreshErrorKind(lastFailure)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},
                {"attempts",Math.Max(0,attempts)},{"returnedPhases",Math.Max(0,returned)},{"failedPhases",Math.Max(0,failures)},{"cancelledPhases",Math.Max(0,cancellations)},{"recoveries",Math.Max(0,recoveries)},
                {"workerQueueWaitMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"cleanupMs",null},{"uiApplication","not_verified"},{"partialApplication","possible"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void ScopedDisplayRefresh(string owner,string episode,string surface,string transition,string phase,string lastFailure,string auxiliaryFailure,DateTime started,DateTime ended,double duration,DateTime episodeStarted,double episodeMs,int requested,int attempted,int returned,bool? snapshot,long failed,long episodes,long recoveries,long changed,long cached,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id)||!Guid.TryParseExact(episode,"N",out id))return;
            if(surface!="profile_graph" && surface!="disk_header")return;
            if(transition!="failed" && transition!="summary" && transition!="recovered")return;
            if(phase!="history" && phase!="snapshot_query" && phase!="snapshot_cached" && phase!="snapshot_validate")return;
            // The requested count is a snapshot. A collection can change while
            // iterating, but a returned call always requires an attempt.
            if(surface=="profile_graph" && (owner.Length!=32 || episode.Length!=32 || phase!="history" ||
                requested<0 || returned<0 || attempted<returned || failed<0 || episodes<0 || recoveries<0 || changed<0 || cached<0))return;
            // Opaque owner/episode IDs link card-local or disk-preparation work.
            // Never copy profile context, captions, snapshot contents or errors.
            try{Event("scoped_display_refresh",new Dictionary<string,object>{{"ownerId",owner},{"episodeId",episode},{"surface",surface},{"transition",transition},{"phase",phase},
                {"lastFailureType",DisplayRefreshErrorKind(lastFailure)},{"auxiliaryFailureType",DisplayRefreshErrorKind(auxiliaryFailure)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},
                {"episodeStartedAtUtc",episodeStarted.ToUniversalTime().ToString("o")},{"episodeElapsedMs",SafeCleanupDuration(episodeMs)},
                {"requestedItems",Math.Max(0,requested)},{"attemptedItems",Math.Max(0,attempted)},{"returnedItems",Math.Max(0,returned)},{"snapshotPresent",snapshot.HasValue?(object)snapshot.Value:null},
                {"failedPasses",Math.Max(0,failed)},{"failureEpisodes",Math.Max(0,episodes)},{"recoveries",Math.Max(0,recoveries)},{"changedErrors",Math.Max(0,changed)},{"cachedObservations",Math.Max(0,cached)},
                {"providerHealth","not_assessed"},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        static string DisplayRefreshErrorKind(string kind){switch(kind){case "none":case "disposed":case "cancelled":case "access_denied":case "io":case "invalid_operation":return kind;default:return "other";}}
        public static void OverallGraphRefresh(string episode,string transition,string phase,string lastFailure,DateTime started,DateTime ended,double duration,DateTime episodeStarted,double episodeMs,int requested,int attempted,int returned,int tooltips,long failed,long episodes,long recoveries,long changed,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(episode,"N",out id))return;
            if(transition!="failed" && transition!="summary" && transition!="recovered")return;
            if(phase!="rebind" && phase!="history" && phase!="tooltip" && phase!="complete")return;
            switch(lastFailure){case "none":case "disposed":case "cancelled":case "access_denied":case "io":case "invalid_operation":break;default:lastFailure="other";break;}
            // Impossible partial-call counts must not appear as measured zeros.
            if(episode.Length!=32 || requested<0 || tooltips<0 || returned<tooltips || attempted<returned ||
                failed<0 || episodes<0 || recoveries<0 || changed<0)return;
            // This owner measures query/rebind/tooltip API work, not native paint
            // or provider recovery. No graph metric, caption or timeline enters.
            try{Event("overall_graph_refresh",new Dictionary<string,object>{{"episodeId",episode},{"transition",transition},{"phase",phase},{"lastFailureType",lastFailure},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(duration)},
                {"episodeStartedAtUtc",episodeStarted.ToUniversalTime().ToString("o")},{"episodeElapsedMs",SafeCleanupDuration(episodeMs)},{"workerQueueWaitMs",null},{"nativeLayoutMs",null},{"nativePaintMs",null},
                {"requestedGraphs",Math.Max(0,requested)},{"historyAttempted",Math.Max(0,attempted)},{"historyReturned",Math.Max(0,returned)},{"tooltipsReturned",Math.Max(0,tooltips)},
                {"failedPasses",Math.Max(0,failed)},{"failureEpisodes",Math.Max(0,episodes)},{"recoveries",Math.Max(0,recoveries)},{"changedErrors",Math.Max(0,changed)},
                {"providerHealth","not_assessed"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void LogCleanupDispatch(string owner,string transition,string lastFailure,DateTime started,DateTime at,double execution,double elapsed,double retryWait,int attempts,int failures,int retainedReturns,bool rootMatches,bool slotReleased,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(transition!="requested" && transition!="failed" && transition!="waiting" && transition!="returned")return;
            // Dispatcher return/slot flags do not certify native release or UI
            // application. Private completion errors/results never cross here.
            try{Event("log_cleanup_dispatch",new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"lastFailureType",MaintenanceErrorKind(lastFailure)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"observedAtUtc",at.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(execution)},
                {"elapsedMs",SafeCleanupDuration(elapsed)},{"retryWaitAndOtherMs",SafeCleanupDuration(retryWait)},{"workerQueueWaitMs",null},{"screenApplicationMs",null},{"layoutMs",null},
                {"attempts",Math.Max(0,attempts)},{"failedAttempts",Math.Max(0,failures)},{"retainedReturns",Math.Max(0,retainedReturns)},{"rootMatches",rootMatches},{"slotReportsReleased",slotReleased},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void LogCleanupCompletion(string owner,string phase,string outcome,string errorType,DateTime started,DateTime ended,double execution,double elapsed,double retryWait,int attempts,int failures,bool attempted,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(phase!="transcript" && phase!="notice" && phase!="callback")return;
            switch(outcome){case "requested":case "blocked":case "returned":case "not_requested":case "queued":case "unavailable":case "failed":break;default:return;}
            // A callback return is not proof of pixels/layout; queue admission is
            // not journal persistence. Unknown phases and private payloads stay out.
            try{Event("log_cleanup_completion",new Dictionary<string,object>{{"ownerId",owner},{"phase",phase},{"outcome",outcome},{"lastFailureType",MaintenanceErrorKind(errorType)},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"executionMs",SafeCleanupDuration(execution)},
                {"phaseElapsedMs",SafeCleanupDuration(elapsed)},{"retryWaitAndOtherMs",SafeCleanupDuration(retryWait)},{"workerQueueWaitMs",null},{"screenApplicationMs",null},{"layoutMs",null},
                {"attempts",Math.Max(0,attempts)},{"failedAttempts",Math.Max(0,failures)},{"workAttempted",attempted},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        static object SafeCleanupDuration(double value){return !Double.IsNaN(value)&&!Double.IsInfinity(value)&&value>=0?(object)Math.Round(value,3):null;}
        public static void LogCleanupRestoration(string owner,string phase,string outcome,string errorType,DateTime started,DateTime ended,double elapsed,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(phase!="progress" && phase!="writers" && phase!="recorder")return;
            if(outcome!="returned" && outcome!="failed" && outcome!="not_requested")return;
            try{Event("log_cleanup_restoration",new Dictionary<string,object>{{"ownerId",owner},{"phase",phase},{"outcome",outcome},{"errorType",MaintenanceErrorKind(errorType)},{"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"phaseElapsedMs",!Double.IsNaN(elapsed)&&!Double.IsInfinity(elapsed)&&elapsed>=0?(object)Math.Round(elapsed,3):null},{"includesRetryWait",phase=="writers"},{"callingManagedThreadId",thread},{"parentId",CurrentId}});}catch{}
        }
        public static void LogMaintenanceAdmission(string owner,string outcome,string rollback,string primaryError,string rollbackError,DateTime started,DateTime ended,double requestMs,double rollbackMs,int attempts,int admitted,int resumed,bool released,int thread) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(owner,"N",out id))return;
            if(outcome!="admitted" && outcome!="failed" && outcome!="cancelled")return;
            if(rollback!="not_needed" && rollback!="released" && rollback!="retained")return;
            primaryError=MaintenanceErrorKind(primaryError);rollbackError=MaintenanceErrorKind(rollbackError);
            try{Event("log_maintenance_admission",new Dictionary<string,object>{{"ownerId",owner},{"outcome",outcome},{"rollback",rollback},{"primaryError",primaryError},{"rollbackError",rollbackError},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"requestExecutionMs",!Double.IsNaN(requestMs)&&!Double.IsInfinity(requestMs)&&requestMs>=0?(object)Math.Round(requestMs,3):null},{"rollbackExecutionMs",!Double.IsNaN(rollbackMs)&&!Double.IsInfinity(rollbackMs)&&rollbackMs>=0?(object)Math.Round(rollbackMs,3):null},
                {"pauseAttempts",Math.Max(0,attempts)},{"admittedPauses",Math.Max(0,admitted)},{"confirmedResumes",Math.Max(0,resumed)},{"ownerReleasedAtEnd",released},{"callingManagedThreadId",thread},{"observerParentId",CurrentId}});}catch{}
        }
        static string MaintenanceErrorKind(string kind){switch(kind){case "none":case "cancelled":case "access_denied":case "io":case "invalid_operation":return kind;default:return "other";}}
        public static void TranscriptCapture(string capture,long revision,string phase,string outcome,string state,string ownership,string reason,string errorType,DateTime started,DateTime ended,double elapsed,int thread,long droppedEvents) {
            if(!enabled)return;Guid id;if(!Guid.TryParseExact(capture,"N",out id))return;
            if(phase!="clear" && phase!="start" && phase!="pause" && phase!="resume" && phase!="stop")return;
            if(outcome!="returned" && outcome!="failed" && outcome!="refused")return;
            if(state!="not_started" && state!="active" && state!="paused" && state!="start_failed" && state!="stop_unconfirmed" && state!="stopped")return;
            if(ownership!="none" && ownership!="owned" && ownership!="owned_uncertain" && ownership!="paused" && ownership!="uncertain" && ownership!="released")return;
            if(reason!="none" && reason!="clear_failed" && reason!="start_failed" && reason!="stop_failed" && reason!="wrong_owner" && reason!="unconfirmed_start" && reason!="unconfirmed_stop" && reason!="prior_unconfirmed")return;
            if(errorType!="none" && errorType!="access_denied" && errorType!="io" && errorType!="invalid_operation")errorType="other";
            try{Event("console_transcript",new Dictionary<string,object>{{"captureId",capture},{"revision",revision},{"phase",phase},{"outcome",outcome},{"state",state},{"ownership",ownership},{"reason",reason},{"errorType",errorType},
                {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended.ToUniversalTime().ToString("o")},{"elapsedMs",!Double.IsNaN(elapsed)&&!Double.IsInfinity(elapsed)&&elapsed>=0?(object)Math.Round(elapsed,3):null},{"hostManagedThreadId",thread},{"retainedHistoryEvictions",Math.Max(0,droppedEvents)},{"observerParentId",CurrentId}});}catch{}
        }
        static string AppendErrorKind(string kind) {
            switch(kind){case null:case "System.ObjectDisposedException":case "System.InvalidOperationException":case "System.ArgumentException":case "System.ComponentModel.Win32Exception":case "System.OutOfMemoryException":return kind;default:return "other";}
        }
        public static void LogDelivery(double elapsed, int program, int game, int shutdown, int pendingProgram, int pendingGame, bool failed) {
            LogDelivery(elapsed,program,game,shutdown,pendingProgram,pendingGame,failed,null);
        }
        public static void LogDelivery(double elapsed, int program, int game, int shutdown, int pendingProgram, int pendingGame, bool failed, LogDeliveryTrace phases) {
            if (!enabled || Double.IsNaN(elapsed) || Double.IsInfinity(elapsed) || elapsed < 0) return;
            try {
                long now=Stopwatch.GetTimestamp();string transition="";
                // An idle visit, buffered game row or healthy sibling view
                // cannot establish recovery of a failed display surface.
                if(phases!=null)logDeliveryBlockedViews=(logDeliveryBlockedViews & ~phases.ConfirmedViews) | phases.FailedViews;
                if(failed){logDeliveryFailurePasses++;if(!logDeliveryBlocked){logDeliveryBlocked=true;transition="failed";}}
                else if(logDeliveryBlocked && logDeliveryBlockedViews==0 && (shutdown>0 || (phases!=null && phases.HasConfirmedDisplay))){logDeliveryBlocked=false;transition="recovered";}
                if(transition=="" && ((!failed && elapsed<10) || (logDeliveryLastNotice!=0 && Ms(now-logDeliveryLastNotice)<30000)))return;
                logDeliveryLastNotice=now;
                RememberUiWork("ui:log-delivery", elapsed, Stopwatch.GetTimestamp());
                var values=new Dictionary<string, object>{{"elapsedMs", Math.Round(elapsed,3)},
                    {"programEntries", Math.Max(0,program)}, {"gameEntries", Math.Max(0,game)}, {"shutdownEntries", Math.Max(0,shutdown)},
                    {"pendingProgram", Math.Max(0,pendingProgram)}, {"pendingGame", Math.Max(0,pendingGame)}, {"failed", failed}, {"phaseMeasured",phases!=null},
                    {"transition",transition},{"failurePasses",logDeliveryFailurePasses}};
                if(phases!=null){phases.Finish();phases.AddFields(values,elapsed,failed);}
                Event("ui_log_delivery",values);
                if(transition=="recovered")logDeliveryFailurePasses=0;
            } catch { } // Recorder failures must not change delivery or its error route.
        }
        public static UiRenderObservation BeginUiRenderObservation(string key) {
            if(!enabled&&!DebugLoggingEnabled)return null;
            try{
                string kind=key!=null&&key.StartsWith("launch-headers:",StringComparison.Ordinal)?"launch-headers":key!=null&&key.StartsWith("launch-section:",StringComparison.Ordinal)?"launch-section":RenderKind(key);
                var trace=new UiRenderObservation(NextUiRenderId(),kind,RenderParent(CurrentId));RenderObservation(trace,"requested","requested");return trace;
            }catch{return null;}
        }
        internal static void RenderObservation(UiRenderObservation trace,string transition,string outcome) {
            try{
                var values=new Dictionary<string,object>{{"batchId",trace.Id},{"kind",trace.Kind},{"parentId",trace.Parent},{"transition",transition},{"outcome",outcome},
                    {"requestedAtUtc",trace.RequestedUtc.ToString("o")},{"observedAtUtc",DateTime.UtcNow.ToString("o")},{"elapsedMs",SafeCleanupDuration(UiRenderObservation.Elapsed(trace.Requested))},
                    {"setupMs",trace.Admitted==0?null:SafeCleanupDuration((trace.Admitted-trace.Requested)*1000.0/Stopwatch.Frequency)},
                    {"firstTimerWaitMs",trace.Admitted==0||trace.FirstPass==0?null:SafeCleanupDuration((trace.FirstPass-trace.Admitted)*1000.0/Stopwatch.Frequency)},
                    {"passCount",trace.Passes},{"passElapsedMs",trace.Passes==0?null:SafeCleanupDuration(trace.PassMs)},{"renderAndProgressMs",trace.Passes==0?null:SafeCleanupDuration(trace.RenderMs)},
                    {"layoutCallMs",trace.Passes==0?null:SafeCleanupDuration(trace.LayoutMs)},{"otherPassMs",trace.Passes==0?null:SafeCleanupDuration(Math.Max(0,trace.PassMs-trace.RenderMs-trace.LayoutMs))},
                    {"finishAttempted",trace.FinishStarted!=0},{"timerDetachAndRegistryReturned",trace.TimerCleanupReturned},{"timerDetachAndRegistryMs",trace.TimerCleanupReturned?SafeCleanupDuration(trace.TimerCleanupMs):null},
                    {"finishHandlerMs",trace.Finished?SafeCleanupDuration(trace.FinishMs):null},{"completionCallbackMs",trace.CallbackAttempted?SafeCleanupDuration(trace.CallbackMs):null},
                    {"finishOtherMs",trace.Finished?SafeCleanupDuration(Math.Max(0,trace.FinishMs-trace.CallbackMs)):null},
                    {"totalEntries",trace.Admitted==0?null:(object)trace.Total},{"completedEntries",trace.Completed},{"retainedEntries",trace.Finished?(object)trace.Retained:null},
                    {"callbackAttempted",trace.CallbackAttempted},{"callbackReturned",trace.CallbackReturned},{"finishObserved",trace.Finished},{"finishBodyReturned",trace.FinishBodyReturned},
                    {"callbacksRetained",trace.Finished?(object)trace.CallbacksRetained:null},{"finishOutcome",trace.FinishOutcome},{"passActive",trace.InPass},{"lastLayoutCallReturned",trace.LayoutReturned},
                    {"physicalRelease","not_verified"},{"nativePaint","not_observed"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId}};
                if(DebugLoggingEnabled){
                    string action=outcome=="cleanup_pending"?"ECC refused or stopped rendering because an earlier resource cleanup owner remains unconfirmed; explicitly stop/retry that owner first":transition=="requested"?"ECC is requesting deferred control construction; admission has not happened":transition=="admitted"?"ECC admitted the batch to its existing 15 ms UI timer; no entry has run yet":transition=="started"?"ECC is starting the first timer pass; the admission-to-first-pass delay includes UI scheduling":transition=="refused"?(outcome=="host_disposed"?"ECC refused rendering because its host was disposed":outcome=="layout_cleanup_pending"?"ECC refused fresh rendering because the same host has unconfirmed layout cleanup; dispose or rebuild that host first":"ECC refused rendering because the application is closing"):transition=="blocked"?"ECC stopped an admitted replacement before executing entries because an older pass left this host layout cleanup unconfirmed":transition=="setup_failed"?"ECC could not finish batch setup; the original error and existing cleanup route remain authoritative":transition=="finish_observed"?(outcome=="Cancelled"?"ECC cancelled this batch because its owner closed, work was replaced or cancellation was requested":outcome=="Failed"?"ECC's render or completion callback reported failure; earlier controls can remain applied":"ECC's entry renderer and optional completion callback reached the finish handler"):outcome=="pass_failed"?"ECC observed a failed UI pass; its finalization receipt distinguishes stopped work from unconfirmed cleanup ownership":outcome=="pass_recovered"?"ECC observed a returning pass after an earlier failed pass":"ECC observed the final pass after its layout call";
                    ActionLog("UI render ("+trace.Kind+"): "+action+" on UI calling thread="+Thread.CurrentThread.ManagedThreadId+". Boundary="+transition+", outcome="+outcome+", entries="+trace.Completed+"/"+(trace.Admitted==0?"unknown":trace.Total.ToString())+", batch="+trace.Id+", parent="+trace.Parent+". ElapsedMs="+values["elapsedMs"]+", setupMs="+values["setupMs"]+", firstTimerWaitMs="+values["firstTimerWaitMs"]+", render/progressMs="+values["renderAndProgressMs"]+", layoutCallMs="+values["layoutCallMs"]+", otherPassMs="+values["otherPassMs"]+", timerDetachAndRegistryMs="+values["timerDetachAndRegistryMs"]+", callbackMs="+values["completionCallbackMs"]+", finishOtherMs="+values["finishOtherMs"]+". Completion callback returned="+trace.CallbackReturned+", finish body returned="+trace.FinishBodyReturned+", pass active="+trace.InPass+". Finish observation can precede remaining pass layout during reentrant cancellation; named entry/callback slots and returned cleanup calls do not prove physical release. Native paint remains unobserved. Phase windows can overlap finish/callback work and must not be added to pass totals.",false,true);
                }
                if(enabled)Event("ui_render_boundary",values);
            }catch{} // Optional observation cannot change rendering/error/cleanup behavior.
        }
        public static void UiRenderCleanup(IDictionary state,string transition,DateTime started,object ended,object elapsed,IDictionary phases) {
            try{
                if(state==null||(!enabled&&!DebugLoggingEnabled)||(transition!="started"&&transition!="finished"))return;
                object id=state["DiagnosticId"];if(!(id is long)||(long)id<=0)return;
                string kind=RenderKind(state["DiagnosticKind"] as string),parent=RenderParent(state["DiagnosticParent"] as string);
                object pending=CleanupFlag(state["CleanupPending"]),required=CleanupFlag(state["ProgressCleanupRequired"]),callbackAttempted=CleanupFlag(state["CallbackAttempted"]),callbackReturned=CleanupFlag(state["CallbackReturned"]),layoutPending=CleanupFlag(state["LayoutReleasePending"]);
                bool finished=transition=="finished";object attempt=state["CleanupAttempt"] is int&&(int)state["CleanupAttempt"]>=0?state["CleanupAttempt"]:null;
                string requested=ConfigSaveChoice(state["RequestedOutcome"],"Completed|Cancelled|Failed","unknown"),ownerOutcome=ConfigSaveChoice(state["Outcome"],"Completed|Cancelled|Failed|Running","unknown");
                var flags=state["CleanupReturned"] as IDictionary;var counts=state["CleanupCounts"] as IDictionary;var failures=state["CleanupErrors"] as IDictionary;
                var returned=new Dictionary<string,object>();var attempts=new Dictionary<string,object>();var errors=new Dictionary<string,object>();var timing=new Dictionary<string,object>();
                foreach(string phase in new[]{"stop","tick","timer","host","registry","progress","scope","borrowed"}){
                    object flag=flags==null?null:flags[phase],count=counts==null?null:counts[phase],error=failures==null?null:failures[phase];
                    var record=error as ErrorRecord;returned[phase]=CleanupFlag(flag);attempts[phase]=count is int&&(int)count>=0?count:null;errors[phase]=RenderFinalizationError(record==null?error:record.Exception);
                }
                // Durations belong to this attempt. The flags, counts and first
                // failures above survive retries and cannot imply time spent again.
                double measured=0;
                bool valid=finished && phases!=null;
                foreach(string phase in new[]{"stop","tick","timer","host","registry","callback","progress","scope","borrowed","state","observer"}){
                    object ms=phases==null?null:phases[phase];
                    timing[phase]=ms is double?SafeCleanupDuration((double)ms):null;
                    if(timing[phase]!=null)measured+=(double)ms;
                    else if(phases!=null && phases.Contains(phase))valid=false;
                }
                string registry=!finished || state["RegistryOutcome"]==null?null:
                    ConfigSaveChoice(state["RegistryOutcome"],"absent|removed|replaced|retained|failed","unknown");
                object recorded=finished?CleanupFlag(state["TerminalRecorded"]):null;
                object retained=finished?CleanupFlag(state["CallbacksRetained"]):null;
                string outcome=!finished?"attempting":pending==null||required==null?"unknown":(bool)pending?"retained":(bool)required?"cleanup_returned":"failure_strip_retained";
                string original=RenderFinalizationError((state["PrimaryFailure"] as ErrorRecord)==null?null:((ErrorRecord)state["PrimaryFailure"]).Exception);
                object duration=elapsed is double?SafeCleanupDuration((double)elapsed):null;
                // Only sequential clocks inside this attempt can be subtracted.
                // Reentrant Finish can run inside render or layout. Its elapsed
                // time cannot be added to the outer pass as separate UI work.
                object residual=valid && duration!=null && timing["state"]!=null && timing["observer"]!=null &&
                    measured<=(double)elapsed?SafeCleanupDuration((double)elapsed-measured):null;
                string observer=finished && timing["observer"]!=null?"cleanup_started_and_terminal_calls":null;
                if(DebugLoggingEnabled)ActionLog("UI cleanup ("+kind+"): ECC "+(!finished?"is attempting independent timer stop, handler detachment, disposal and required progress cleanup":outcome=="unknown"?"could not establish the cleanup outcome":Object.Equals(pending,true)?"could not confirm every required resource cleanup call. Its owner remains retained for explicit retry":"finished the required resource cleanup calls; earlier row/callback/layout outcomes remain unchanged")+" on UI calling thread="+Thread.CurrentThread.ManagedThreadId+". Boundary="+transition+", outcome="+outcome+", attempt="+attempt+", requested finish="+requested+", owner outcome="+ownerOutcome+", original="+original+", resource pending="+pending+", layout pending="+layoutPending+", completion callback attempted/returned="+callbackAttempted+"/"+callbackReturned+". Returned stop/tick-detach/timer-dispose/host-detach="+returned["stop"]+"/"+returned["tick"]+"/"+returned["timer"]+"/"+returned["host"]+", progress required="+required+", progress/scope returned="+returned["progress"]+"/"+returned["scope"]+". Started UTC="+started.ToUniversalTime().ToString("o")+", ended UTC="+(ended is DateTime?((DateTime)ended).ToUniversalTime().ToString("o"):"not_observed")+", elapsedMs="+duration+"; measured phases: "+FileBoundaryTiming(timing)+"The callback phase is application work. "+
                    (finished?"Registry="+(registry??"unknown")+", borrowed scope returned="+(returned["borrowed"]??"unknown")+
                    ", callback slots retained="+(retained??"unknown")+", terminal latch="+(recorded??"unknown")+". The latch cannot confirm delivery. "+
                    (observer==null?"Observer cost is unknown. ":"Observer time covers the opening cleanup record and terminal calls made in this attempt. It excludes this closing record and timing probes. ")+
                    "Unassigned time in ms="+(residual??"unknown")+". Cleanup can overlap render, layout or finish. ":"")+
                    "The total includes application and release work. Only explicit cleanup or owner disposal retries remaining release calls; stale ticks and ordinary admission do not retry or replay rows/callbacks. A failure strip may remain intentionally host-owned. Call return is not native paint or physical memory release. Batch="+id+", parent="+parent+".",false,true);
                if(enabled)Event("ui_render_cleanup",new Dictionary<string,object>{{"batchId",id},{"kind",kind},{"parentId",parent},{"transition",transition},{"outcome",outcome},{"requestedOutcome",requested},{"ownerOutcome",ownerOutcome},{"attempt",attempt},{"pending",pending},{"layoutPending",layoutPending},{"progressRequired",required},{"callbackAttempted",callbackAttempted},{"callbackReturned",callbackReturned},{"originalFailureType",original},{"returned",returned},{"attemptCounts",attempts},{"historicalFailureTypes",errors},{"phaseMs",timing},
                    {"registryOutcome",registry},{"terminalRecorded",recorded},{"callbacksRetained",retained},{"residualMs",residual},
                    {"timerReleasedByScope",CleanupFlag(state["TimerReleasedByScope"])},{"progressPreviouslyDisposed",CleanupFlag(state["ProgressPreviouslyDisposed"])},
                    {"observerScope",observer},{"timingScope",finished?"inside_cleanup_attempt":null},{"overlap",finished?"may_overlap_render_layout_or_finish":null},
                    {"startedAtUtc",started.ToUniversalTime().ToString("o")},{"endedAtUtc",ended is DateTime?((DateTime)ended).ToUniversalTime().ToString("o"):null},{"elapsedMs",duration},{"physicalRelease","not_verified"},{"nativePaint","not_observed"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId}});
            }catch{} // Private ownership/error records never enter the scalar projection.
        }
        static object CleanupFlag(object value){return value is bool?value:null;}
        static string RenderFinalizationError(object value) {
            // An empty PowerShell subexpression can cross IDictionary as the
            // AutomationNull sentinel. Absence is not an unclassified failure.
            if(value==null||Object.ReferenceEquals(value,System.Management.Automation.Internal.AutomationNull.Value))return "none";
            var wrapped=value as PSObject;return ConfigSaveError(wrapped==null?value:wrapped.BaseObject);
        }
        public static void UiRenderPassFinalization(IDictionary raw) {
            // Copy fixed scalar evidence, never private ErrorRecords, controls or
            // exception text. Native timer/cleanup errors retain their original owner.
            try{
                if(raw==null||(!enabled&&!DebugLoggingEnabled))return;
                object id=raw["BatchId"];if(!(id is long)||(long)id<=0)return;
                string kind=RenderKind(raw["Kind"] as string),parent=RenderParent(raw["Parent"] as string);
                string outcome=ConfigSaveChoice(raw["Outcome"],"Completed|Cancelled|Failed|Running","unknown"),phase=ConfigSaveChoice(raw["Phase"],"none|suspend|render|progress|layout_release|layout_guard|cleanup_guard|cleanup_release|completion_callback|finish","unknown");
                string primary=RenderFinalizationError(raw["Primary"]),layout=RenderFinalizationError(raw["Layout"]),finish=RenderFinalizationError(raw["Finish"]);
                var times=FileBoundaryPhases(raw,new[]{"ElapsedMs","RenderMs","LayoutMs","FinishMs"});
                var flags=new Dictionary<string,object>();foreach(string name in new[]{"LayoutAttempted","LayoutReturned","LayoutPending","FinishReturned","Finished","CallbacksRetained"})flags[name]=raw[name] is bool?raw[name]:null;
                object retained=raw["RetainedEntries"] is int && (int)raw["RetainedEntries"]>=0?raw["RetainedEntries"]:null;
                string started=raw["Started"] is DateTime?((DateTime)raw["Started"]).ToUniversalTime().ToString("o"):null,ended=raw["Ended"] is DateTime?((DateTime)raw["Ended"]).ToUniversalTime().ToString("o"):null;
                if(DebugLoggingEnabled)ActionLog("UI finalization ("+kind+"): ECC "+(phase=="layout_release"?"could not confirm native layout release":layout!="none"?"retained a layout cleanup failure beside the original work failure":phase=="completion_callback"?"caught a failing completion callback after layout returned":phase=="cleanup_release"?"could not confirm every release call after the requested finish":outcome=="Failed"?"stopped failed UI work before any success callback":outcome=="Cancelled"?"kept cancelled or disposed-owner work from updating old controls":"finished this UI pass and its completion work")+" on UI calling thread="+Thread.CurrentThread.ManagedThreadId+". Outcome="+outcome+", phase="+phase+", original="+primary+", layout="+layout+", finish="+finish+". Layout attempted/returned="+flags["LayoutAttempted"]+"/"+flags["LayoutReturned"]+", layout ownership uncertain="+flags["LayoutPending"]+", finish call returned="+flags["FinishReturned"]+", retained entries="+retained+", callback slots retained="+flags["CallbacksRetained"]+". Elapsed/render/layout/finish ms="+times["ElapsedMs"]+"/"+times["RenderMs"]+"/"+times["LayoutMs"]+"/"+times["FinishMs"]+". Failed layout is not retried or layered on the same host; dispose or rebuild that host before fresh work. Returned calls and cleared slots do not prove native paint or physical release. Batch="+id+", admitting parent="+parent+".",false,true);
                if(enabled)Event("ui_render_finalization",new Dictionary<string,object>{{"batchId",id},{"kind",kind},{"parentId",parent},{"outcome",outcome},{"phase",phase},{"primaryFailureType",primary},{"layoutFailureType",layout},{"finishFailureType",finish},{"startedAtUtc",started},{"endedAtUtc",ended},{"phaseMs",times},{"flags",flags},{"retainedEntries",retained},{"nativePaint","not_observed"},{"physicalRelease","not_verified"},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId}});
            }catch{} // Optional metadata cannot escape a native callback.
        }
        static string RenderKind(string kind) {
            switch(kind){case "dashboard":case "profiles-list":case "profile-fields":case "launch-headers":case "launch-section":return kind;default:return "other";}
        }
        static string RenderParent(string parent) {
            ulong value;return UInt64.TryParse(parent,out value)&&value>0?value.ToString(System.Globalization.CultureInfo.InvariantCulture):null;
        }
        static long renderSequence;
        public static long NextUiRenderId(){return Interlocked.Increment(ref renderSequence);}
        // The four deferred callbacks run inside the render portion of a pass.
        // A private clock keeps their elapsed time separate from admission and
        // timer wait. Never push a span over the timer or retain callback data.
        public static DeferredRenderItem BeginDeferredRenderItem(long batchId,string kind,int index,string parent) {
            try {
                if(batchId<=0 || index<0 || (!enabled && !DebugLoggingEnabled))return null;
                string category=RenderKind(kind);
                if(category=="dashboard" || category=="other")return null;
                return new DeferredRenderItem(batchId,category,index,RenderParent(parent));
            }catch{return null;}
        }
        public sealed class DeferredRenderItem {
            static readonly string[] phases={"dispatch","build","bind","attach","layout","finalize"};
            readonly long[] ticks=new long[phases.Length];
            readonly long batchId,started;
            readonly string kind,parent,session;
            readonly bool recording;
            readonly int index;
            readonly DateTime startedUtc;
            int phase,finished;
            long changed;
            internal DeferredRenderItem(long id,string category,int ordinal,string admittingParent) {
                batchId=id;kind=category;index=ordinal;parent=admittingParent;
                recording=enabled;session=sessionId;
                startedUtc=DateTime.UtcNow;changed=started=Stopwatch.GetTimestamp();
            }
            public void Stage(string name) {
                if(finished!=0)return;
                int next=Array.IndexOf(phases,name);
                if(next<0 || next==phase)return;
                long now=Stopwatch.GetTimestamp();
                ticks[phase]+=now-changed;changed=now;phase=next;
            }
            public void Finish(string outcome) {
                if(Interlocked.Exchange(ref finished,1)!=0)return;
                try {
                    long now=Stopwatch.GetTimestamp();
                    double elapsed=Ms(now-started);
                    // Same threshold as UiRenderPass. No event, message or
                    // phase dictionary on the fast successful path.
                    if(outcome=="Completed" && elapsed<10)return;
                    if(outcome!="Completed" && outcome!="Cancelled" && outcome!="Failed")outcome="unknown";
                    DateTime endedUtc=DateTime.UtcNow;
                    ticks[phase]+=now-changed;
                    bool record=recording && enabled && sessionId==session, debug=DebugLoggingEnabled;
                    if(!record && !debug)return;
                    var times=new Dictionary<string,object>(phases.Length);
                    for(int i=0;i<phases.Length;i++)times[phases[i]]=Math.Round(Ms(ticks[i]),3);
                    int thread=Thread.CurrentThread.ManagedThreadId;
                    // Stage intervals partition this callback. They overlap
                    // render time and can include work in nested UI handlers.
                    if(record)Event("ui_render_deferred_item",new Dictionary<string,object>{
                        {"batchId",batchId},{"kind",kind},{"index",index},{"parentId",parent},{"outcome",outcome},{"phase",phases[phase]},
                        {"startedAtUtc",startedUtc.ToString("o")},{"endedAtUtc",endedUtc.ToString("o")},{"elapsedMs",Math.Round(elapsed,3)},
                        {"phaseMs",times},{"timingScope","inside_render"},{"callingManagedThreadId",thread}});
                    if(debug)ActionLog("Deferred UI item "+kind+" at index "+index+" in batch "+batchId+" on UI thread "+thread+
                        ". Admitting parent="+(parent??"unknown")+". Outcome="+outcome+", last phase="+phases[phase]+
                        ". Callback took "+Math.Round(elapsed,3)+" ms including dispatch="+times["dispatch"]+", build="+times["build"]+
                        ", bind="+times["bind"]+", attach="+times["attach"]+", layout="+times["layout"]+", finalize="+times["finalize"]+
                        " ms. This time is included in the render pass. Native paint is unconfirmed.",false,true);
                }catch{} // A recorder or Debug failure cannot replace the renderer outcome.
            }
        }
        // Targeted dashboard rebuild work only; no profile key, caption or argument.
        // The span owns nested construction stages and explicitly restores timer context.
        public static DiagnosticSpan BeginDashboardItem(long batchId,int index,string parent) {
            if(!enabled)return null;
            var span=Begin("ui:dashboard-card","GUI.psm1:_RenderDashboardCard",RenderParent(parent));
            Event("ui_render_item",new Dictionary<string,object>{{"batchId",batchId>0?(object)batchId:null},{"index",Math.Max(0,index)},{"spanId",span.Id}});
            return span;
        }
        // One record for a slow/failed cooperative pass, never one per field or idle tick.
        // Parent is the admitting span; it need not still be current on the timer thread.
        public static void UiRenderPass(long batchId,string kind,string parent,double elapsed,double render,double layout,int completed,int remaining,bool failed) {
            UiRenderPass(batchId,kind,parent,elapsed,render,layout,completed,remaining,failed,Double.NaN);
        }
        // EndPass and finalization reporting run inside otherMs. This subset
        // excludes earlier cleanup observers and publication of this event.
        public static void UiRenderPass(long batchId,string kind,string parent,double elapsed,double render,double layout,int completed,int remaining,bool failed,double observerTailMs) {
            if(!enabled || Double.IsNaN(elapsed)||Double.IsInfinity(elapsed)||elapsed<0||(!failed&&elapsed<10))return;
            try {
                string category=RenderKind(kind);
                RememberUiWork("ui:render:"+category,elapsed,Stopwatch.GetTimestamp());
                bool valid=!Double.IsNaN(render)&&!Double.IsInfinity(render)&&render>=0&&!Double.IsNaN(layout)&&!Double.IsInfinity(layout)&&layout>=0&&render+layout<=elapsed+0.001;
                Event("ui_render_pass",new Dictionary<string,object>{{"batchId",batchId>0?(object)batchId:null},{"kind",category},{"parentId",RenderParent(parent)},{"elapsedMs",Math.Round(elapsed,3)},
                    {"renderMs",valid?(object)Math.Round(render,3):null},{"layoutMs",valid?(object)Math.Round(layout,3):null},
                    {"otherMs",valid?(object)Math.Round(Math.Max(0,elapsed-render-layout),3):null},
                    {"observerTailMs",valid && observerTailMs<=elapsed-render-layout?SafeCleanupDuration(observerTailMs):null},
                    {"completedEntries",Math.Max(0,completed)},{"remainingEntries",Math.Max(0,remaining)},{"failed",failed}});
            }catch{} // Diagnostic failure must not change rendering or cleanup.
        }
        // Emitted after callback/entry release. Duration includes timer waits and user delay.
        public static void UiRenderBatch(long batchId,string kind,string parent,string outcome,double elapsed,int entries,int completed,int retainedEntries,bool callbacksRetained) {
            if(!enabled)return;
            try {
                string terminal=outcome=="Completed"||outcome=="Failed"||outcome=="Cancelled"?outcome:"unknown";
                Event("ui_render_batch",new Dictionary<string,object>{{"batchId",batchId>0?(object)batchId:null},{"kind",RenderKind(kind)},{"parentId",RenderParent(parent)},{"outcome",terminal},
                    {"elapsedMs",Double.IsNaN(elapsed)||Double.IsInfinity(elapsed)||elapsed<0?null:(object)Math.Round(elapsed,3)},
                    {"totalEntries",Math.Max(0,entries)},{"completedEntries",Math.Max(0,completed)},
                    {"retainedEntries",Math.Max(0,retainedEntries)},{"callbacksRetained",callbacksRetained}});
            }catch{}
        }
        public static void Timing(string area, double elapsed) {
            RememberUiWork(area,elapsed,Stopwatch.GetTimestamp());
            Event("existing_ui_timing", new Dictionary<string, object>{{"area", area}, {"elapsedMs", Math.Round(elapsed, 3)}, {"parentId", CurrentId}});
        }
        public static void LogSignal(string source, string level) {
            Event("log_signal", new Dictionary<string, object>{{"source", source}, {"level", level}, {"parentId", CurrentId}});
        }
        public static void Note(string name) { Event("marker", new Dictionary<string, object>{{"name", name}, {"parentId", CurrentId}}); }
        public static void Profile(string prefix) {
            if (!String.IsNullOrWhiteSpace(prefix)) Event("profile_context", new Dictionary<string, object>{{"id", CurrentId}, {"profile", prefix}});
        }
        public static void CountMetric(string name, int count) {
            Event("size_context", new Dictionary<string, object>{{"id", CurrentId}, {"name", name}, {"count", count}});
        }
        public static void HostInfo(string root, string powerShellVersion) {
            Event("host_info", new Dictionary<string, object>{{"appRoot", root}, {"powerShellVersion", powerShellVersion},
                {"is64BitProcess", Environment.Is64BitProcess}, {"osVersion", Environment.OSVersion.VersionString}});
        }
        public static void CommandCategory(string command, bool forceRest, bool forceApi) {
            if (!enabled) return;
            string verb = "other";
            if (!String.IsNullOrWhiteSpace(command)) {
                string candidate = command.TrimStart().Split(new char[]{' ', '\t', '\r', '\n'}, 2)[0].TrimStart('/','!').ToLowerInvariant();
                // Only public known verbs; no arbitrary pasted token or arguments.
                foreach (string allowed in new string[]{"players","list","status","help","save","save-all","savegame","shutdown","stop","quit","restart","additem","addvehicle","give","say","broadcast","servermsg","togglepause","dostop","info","getplayers"})
                    if (candidate == allowed) { verb = candidate; break; }
            }
            Event("command_category", new Dictionary<string, object>{{"id", CurrentId}, {"verb", verb}, {"forceRest", forceRest}, {"forceApi", forceApi}});
        }

        static void Event(string kind, Dictionary<string, object> data) {
            lock(queueGate){
            if (!enabled) return;
            if (queue.Count >= 8192) { queueFullDrops++; Interlocked.Increment(ref dropped); return; }
            if (data == null) data = new Dictionary<string, object>();
            data["event"] = kind; data["atUtc"] = DateTime.UtcNow.ToString("o"); data["session"] = sessionId;
            data["threadId"] = GetCurrentThreadId();
            queue.Enqueue(data); wake.Set();
            }
        }
        static object Count(string key) {
            try {
                if (shared == null || !shared.Contains(key)) return null;
                object value = shared[key]; if (value == null) return null;
                var collection = value as ICollection;
                if (collection != null) return collection.Count;
                var property = value.GetType().GetProperty("Count");
                return property == null ? null : property.GetValue(value, null);
            } catch { return null; }
        }
        static void ResetUiPulseBaseline() {
            pulseCpuAvailable=ReadUiCpu(out pulseKernelTime,out pulseUserTime);
            pulseCpuAt=Stopwatch.GetTimestamp();
            pulseGc0=GC.CollectionCount(0);pulseGc1=GC.CollectionCount(1);pulseGc2=GC.CollectionCount(2);
            previousPulseMessageCount=uiMessageCount;
            Interlocked.Exchange(ref heartbeat,Stopwatch.GetTimestamp());
        }
        static bool ReadUiCpu(out long kernel,out long user) {
            kernel=user=0;
            try { long created,exited;return GetThreadTimes(GetCurrentThread(),out created,out exited,out kernel,out user); }
            catch { return false; }
        }
        // Copy only the references required by this pass. Never wait for the
        // synchronized state table or hold it while invoking any owner API.
        static readonly string[] uiSourceKeys={"EccOperations","UiFontDiagnostics","UiRenderDiagnostics","GuiLifetime","GuiPopupScopes"};
        static readonly string[] recorderSourceKeys={"EccOperations","PerformanceHistory","LogTailDiagnostics","SensorOwnershipHealth","NativeCounterOwnershipHealth","GameParserQueue"};
        static IDictionary RetentionSources(string[] keys,out string status) {
            var sources=new Hashtable();var state=shared;
            status="absent";if(state==null)return sources;
            object gate=state.SyncRoot;
            if(!Monitor.TryEnter(gate)){status="busy";return sources;}
            try{
                foreach(string key in keys)sources[key]=state[key];
                status="available";return sources;
            }finally{Monitor.Exit(gate);}
        }
        static object MapCount(IDictionary map,string key) {
            try {
                object value=map==null?null:map[key];if(value==null)return null;
                var collection=value as ICollection;
                if(collection!=null){int count=collection.Count;return count<0?null:(object)count;}
                // Generic collections can expose Count without ICollection.
                // Never serialize an arbitrary property's contents as a count.
                var property=value.GetType().GetProperty("Count");
                if(property==null || (property.PropertyType!=typeof(int) && property.PropertyType!=typeof(long)))return null;
                object result=property.GetValue(value,null);
                return Convert.ToInt64(result)<0?null:result;
            }catch{return null;}
        }
        sealed class RetentionObservation {
            internal string Status="absent",Error="none";
            internal Dictionary<string,object> Counts,ReleaseHealth,RetentionHealth;
        }
        static RetentionObservation ObserveRetention(string role,object owner) {
            var result=new RetentionObservation();if(owner==null)return result;
            var wrapped=owner as PSObject;if(wrapped!=null)owner=wrapped.BaseObject;
            // Only these native APIs promise nonwaiting passive snapshots. Never
            // invoke a lookalike method supplied by an unexpected owner object.
            string expected=role=="fonts"?"Ecc.UiFontPool":role=="history"?"Ecc.PerformanceHistory":"Ecc.OperationManager";
            if(owner==null || owner.GetType().FullName!=expected){result.Status="unsupported";return result;}
            try {
                var method=owner.GetType().GetMethod("GetDiagnosticRetention");
                if(method==null){result.Status="unsupported";return result;}
                object raw=method.Invoke(owner,null);
                // Each allowed native API returns null only when TryEnter loses.
                if(raw==null){result.Status="busy";return result;}
                var counts=raw as IDictionary;
                string[] keys=role=="fonts"?new[]{"registeredFonts","references","retiredFonts","retiredReferences"}:
                    role=="history"?new[]{"timelines","samples","capacityPerTimeline","timelineLimit","retentionSeconds"}:
                    new[]{"active","pending","history","resources","debugPending"};
                var safe=new Dictionary<string,object>();
                foreach(string key in keys){
                    object value=counts==null?null:counts[key];
                    if(!(value is int || value is long || value is double || value is float)){result.Status="invalid";return result;}
                    double number=Convert.ToDouble(value,System.Globalization.CultureInfo.InvariantCulture);
                    if(Double.IsNaN(number)||Double.IsInfinity(number)||number<0||(key!="retentionSeconds" && number!=Math.Truncate(number))){result.Status="invalid";return result;}
                    safe[key]=value;
                }
                result.Counts=safe;result.Status="available";if(role=="history")result.RetentionHealth=SafeHistoryRetentionHealth(counts["retentionHealth"] as IDictionary);if(role=="fonts")result.ReleaseHealth=SafeFontReleaseHealth(counts["releaseHealth"] as IDictionary);return result;
            }catch(Exception error){result.Status="failed";result.Error=SnapshotError(error.GetBaseException());return result;}
        }
        // The native owner returns only scalars; retain the same allowlist at
        // the recording boundary. Old loaded types keep their useful base counts
        // with unknown detail. Never copy timeline/generation/metric strings.
        static Dictionary<string,object> SafeHistoryRetentionHealth(IDictionary raw) {
            if(raw==null)return null;Guid id;string owner=raw["ownerId"] as string;
            if(!Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"ownerId",owner}};
            foreach(string key in new[]{"appendAttempts","accepted","refusedExpired","refusedTimelineLimit","rejectedOrder","expiredSamples","overwrittenSamples","expiredTimelines","createdTimelines","callingManagedThreadId"}){
                object n=raw[key];if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"lastAdvanceSeconds","oldestSampleSeconds","newestSampleSeconds","oldestAgeAtAdvanceSeconds","newestAgeAtAdvanceSeconds","snapshotMs"}){
                object n=raw[key];if(n==null){if(key=="snapshotMs")return null;safe[key]=null;continue;}
                if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;
            }
            foreach(string date in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[date] as string;
                if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[date]=at.ToString("o");}
            return safe;
        }
        static void ObserveHistoryRetention(Dictionary<string,object> health,long now) {
            if(health==null || !DebugLoggingEnabled)return;
            try{
                string owner=(string)health["ownerId"];
                if(owner!=historyRetentionOwner){historyRetentionOwner=owner;historyRetentionLastNotice=0;historyRetentionRefusalsSeen=historyRetentionRemovalsSeen=0;}
                long refused=Convert.ToInt64(health["refusedExpired"])+Convert.ToInt64(health["refusedTimelineLimit"])+Convert.ToInt64(health["rejectedOrder"]);
                long removed=Convert.ToInt64(health["expiredSamples"])+Convert.ToInt64(health["overwrittenSamples"]);
                bool due=historyRetentionLastNotice==0 || Ms(now-historyRetentionLastNotice)>=30000;
                if(!due || (refused<=historyRetentionRefusalsSeen && removed-historyRetentionRemovalsSeen<128))return;
                // Advance before optional output: a failed/absent human sink can
                // neither replay append/prune nor block independent REC evidence.
                historyRetentionLastNotice=now;historyRetentionRefusalsSeen=refused;historyRetentionRemovalsSeen=removed;
                ActionLog("ECC observed bounded performance history on the recorder caller: "+health["accepted"]+" samples accepted; "+health["refusedExpired"]+" expired admissions refused, "+health["refusedTimelineLimit"]+" timeline-cap admissions refused and "+health["rejectedOrder"]+" ordering errors. "+health["expiredSamples"]+" samples expired and "+health["overwrittenSamples"]+" were overwritten at ring capacity; "+health["expiredTimelines"]+" empty timeline records were removed. These are cumulative reference-removal facts, not physical memory release or provider recovery. The passive snapshot on managed thread "+health["callingManagedThreadId"]+" took "+Convert.ToDouble(health["snapshotMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms; ages refer to the last logical history advance and this snapshot does not prune.",false,true);
            }catch{} // Observability cannot turn a retained sample into failure.
        }
        static Dictionary<string,object> SafeFontReleaseHealth(IDictionary raw){
            if(raw==null)return null;
            var safe=new Dictionary<string,object>();
            foreach(string key in new[]{"revision","attempts","failures","retries","returned","recovered","removedOwners","unconfirmedRemovals","failedRetained","zeroReferenceRetired","lastThread"}){
                object value=raw[key];if(!(value is int || value is long)||Convert.ToInt64(value)<0)return null;safe[key]=value;
            }
            // Legacy pools expose two totals without their intersection. Do
            // not infer which unused fonts failed from those totals alone.
            object failedZero=raw.Contains("failedZeroReference")?raw["failedZeroReference"]:null;
            if(failedZero is int || failedZero is long){
                long n=Convert.ToInt64(failedZero),failed=Convert.ToInt64(safe["failedRetained"]),unused=Convert.ToInt64(safe["zeroReferenceRetired"]);
                if(n>=0 && n<=failed && n<=unused){
                    safe["failedZeroReference"]=n;
                    safe["failedWithReferences"]=failed-n;
                    safe["zeroReferenceWithoutFailure"]=unused-n;
                }
            }
            foreach(string key in new[]{"lastDurationMs","oldestFailedAgeMs"}){
                object value=raw[key];if(!(value is double || value is float || value is int || value is long))return null;
                double number=Convert.ToDouble(value);if(Double.IsNaN(number)||Double.IsInfinity(number)||number<0)return null;safe[key]=number;
            }
            string origin=raw["lastOrigin"] as string,kind=raw["lastFailureKind"] as string;
            if(origin!="none" && origin!="retire" && origin!="owner_release" && origin!="binding_release" && origin!="binding_finalizer")return null;
            if(kind!="none" && kind!="io" && kind!="access_denied" && kind!="disposed" && kind!="cancelled" && kind!="invalid_operation" && kind!="native" && kind!="other")return null;
            safe["lastOrigin"]=origin;safe["lastFailureKind"]=kind;
            foreach(string key in new[]{"lastStartedAtUtc","lastEndedAtUtc","lastFailedAtUtc","lastRecoveredAtUtc"}){
                object value=raw[key];if(value==null){safe[key]=null;continue;}DateTime at;
                if(!(value is string)||!DateTime.TryParseExact((string)value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at))return null;
                safe[key]=at.ToUniversalTime().ToString("o");
            }
            return safe; // Never copy font keys/family names, controls or raw errors.
        }
        static void ObserveFontReleaseHealth(Dictionary<string,object> health){
            if(health==null)return; // An absent/busy/legacy snapshot cannot recover release.
            long failures=Convert.ToInt64(health["failures"]),recoveries=Convert.ToInt64(health["recovered"]),pending=Convert.ToInt64(health["failedRetained"]);
            bool newFailure=failures>fontReleaseFailuresSeen,newRecovery=recoveries>fontReleaseRecoveriesSeen,blocked=pending>0;
            long now=Stopwatch.GetTimestamp();bool due=fontReleaseLastNotice==0 || Ms(now-fontReleaseLastNotice)>=30000;
            string transition=null;
            if(blocked && (!fontReleaseSeen || !fontReleaseBlocked))transition="retained";
            else if(!blocked && fontReleaseBlocked)transition="recovered";
            else if(!blocked && newFailure)transition=newRecovery?"history_recovered":"history_uncertain";
            else if(blocked && due)transition="summary";
            // Advance observation before best-effort publication. A failed sink
            // never causes disposal/retry replay or false ownership rollback.
            fontReleaseSeen=true;fontReleaseBlocked=blocked;fontReleaseFailuresSeen=failures;fontReleaseRecoveriesSeen=recoveries;
            if(transition==null)return;fontReleaseLastNotice=now;
            bool historical=transition=="history_recovered" || transition=="history_uncertain";
            if(transition!="summary"){
                string message=historical?"ECC observed an earlier font release failure. The current snapshot has no failed retained fonts; returned native calls and removed ownership records are tracked separately.":
                    blocked?"ECC retained retired font ownership after a native font release failed. Existing cleanup can retry it; live font references are counted separately. This is not proof of a leak.":
                    "ECC font release snapshot no longer contains failed retained fonts after cleanup retry. Native call return and ownership removal remain separate evidence.";
                // Never run on the finalizer: this is the existing UI snapshot
                // owner, only while REC is requested. Caller errors still propagate.
                try{var output=shared==null?null:shared["LogQueue"] as ConcurrentQueue<string>;if(output!=null)output.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"]["+(blocked || historical?"WARN":"INFO")+"][Memory] "+message);}catch{}
            }
            if(DebugLoggingEnabled)ActionLog("ECC observed font release "+transition+" from the UI memory snapshot: "+pending+" failed retained fonts; the last native attempt came through "+FontReleaseOrigin((string)health["lastOrigin"])+" on managed thread "+health["lastThread"]+" and took "+Convert.ToDouble(health["lastDurationMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms. Observation does not retry disposal or establish all GDI handles were released.",false,true);
            var record=new Dictionary<string,object>(health);record["transition"]=transition;record["observingManagedThreadId"]=Thread.CurrentThread.ManagedThreadId;record["parentId"]=CurrentId;
            Event("font_release_health",record);
        }
        static string FontReleaseOrigin(string origin){switch(origin){case "binding_finalizer":return "the guarded binding finalizer body";case "binding_release":return "native binding cleanup";case "retire":return "explicit pool retirement";case "owner_release":return "the existing font owner";default:return "an unobserved attempt";}}
        static string SnapshotError(Exception error){
            if(error is System.IO.IOException)return "io";if(error is UnauthorizedAccessException)return "access_denied";
            if(error is ObjectDisposedException)return "disposed";if(error is OperationCanceledException)return "cancelled";
            if(error is InvalidOperationException)return "invalid_operation";return "other";
        }
        sealed class WorkspaceRetentionObservation {
            internal string Status="absent",Error="none";
            internal Dictionary<string,object> Counts;
        }
        static WorkspaceRetentionObservation ObserveWorkspaceRetention(IDictionary lifetime){
            var result=new WorkspaceRetentionObservation();
            try{
                // Enumerate only the existing UI lifetime registry, never the
                // control tree or delegates. No new host reference is retained.
                var entries=lifetime==null?null:lifetime["Resources"] as IList;
                if(entries==null)return result;object host=null;
                foreach(object value in entries){var entry=value as IDictionary;if(entry==null)continue;object owner=entry["Resource"];var wrapped=owner as PSObject;if(wrapped!=null)owner=wrapped.BaseObject;
                    if(owner==null || owner.GetType().FullName!="Ecc.ToolWorkspace")continue;
                    if(host!=null && !Object.ReferenceEquals(host,owner)){result.Status="ambiguous";return result;}host=owner;
                }
                if(host==null)return result;var method=host.GetType().GetMethod("GetDiagnosticRetention");
                if(method==null){result.Status="unsupported";return result;}
                var raw=method.Invoke(host,null) as IDictionary;
                string status=raw==null?null:raw["status"] as string;
                if(status=="wrong_thread"){result.Status="wrong_thread";return result;}
                if(status!="available" && status!="disposed"){result.Status="invalid";return result;}
                var safe=SafeWorkspaceRetention(raw);if(safe==null){result.Status="invalid";return result;}
                result.Counts=safe;result.Status="available";return result;
            }catch(Exception error){result.Status="failed";result.Error=SnapshotError(error.GetBaseException());return result;}
        }
        static Dictionary<string,object> SafeWorkspaceModels(IDictionary raw){
            if(raw==null || !raw.Contains("status"))return null;string status=raw["status"] as string;if(status!="available" && status!="partial")return null;
            var safe=new Dictionary<string,object>{{"status",status}};
            foreach(string key in new[]{"configEditors","hytaleManagers","unknownConfigOwners","unknownHytaleOwners","unknownModelTags","modelToolReferences","duplicateModelTags"}){
                if(!raw.Contains(key))return null;object n=raw[key];if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            bool unknownConfig=Convert.ToInt64(safe["unknownConfigOwners"])>0,unknownHytale=Convert.ToInt64(safe["unknownHytaleOwners"])>0;
            bool partial=unknownConfig || unknownHytale || Convert.ToInt64(safe["unknownModelTags"])>0;if((status=="partial")!=partial)return null;
            foreach(string key in new[]{"configModels","configValueEntries","configMatchEntries","configRows","configRetiredControls","configPendingOperations","configOperationEntries","configOriginalChars","configClosedOwners","configSavingOwners","hytaleDraftEntries","hytaleRows","hytaleBusyOwners","hytaleClosedOwners","hytaleOperationReferences","hytaleRenderOperationReferences","hytaleChannelReferences"}){
                if(!raw.Contains(key))return null;object n=raw[key];bool unknown=key.StartsWith("config",StringComparison.Ordinal)?unknownConfig:unknownHytale;
                if(unknown){if(n!=null)return null;}else if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if(!raw.Contains("captureMs"))return null;object cost=raw["captureMs"];if(!(cost is double)||Double.IsNaN((double)cost)||Double.IsInfinity((double)cost)||(double)cost<0)return null;safe["captureMs"]=cost;
            foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw.Contains(key)?raw[key] as string:null;
                if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            return safe; // Only scalar sizes; no Tag dictionaries or config text escapes.
        }
        static Dictionary<string,object> SafeNativeCounterOwnership(IDictionary raw){
            if(raw==null || (raw["status"] as string)!="available")return null;
            Guid id;string owner=raw["ownerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"status","available"},{"ownerId",owner},{"entryCapacity",null},{"nativeReleaseVerified",false},{"providerHealth","not_assessed"}};
            foreach(string key in new[]{"ownerManagedThreadId","callingManagedThreadId","queryReferences","trackedCounterEntries","counterEntryStorageCapacity","configurePasses","configureReturned","configureReused","queryAcquisitions","closeAttempts","closeApiReturned","closeAcknowledged","queryReferencesRemoved","counterEntriesRemoved","closeFailures","failureEpisodes","recoveredCloses","sharedReaderReferences","observedAtTicks","configuredDriveCount","lastCloseCode"}){
                object n=raw.Contains(key)?raw[key]:null;bool nullable=key=="configuredDriveCount"||key=="lastCloseCode";
                if(n==null){if(!nullable)return null;}else if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"configured","disposed","cleanupPending"}){if(!(raw[key] is bool))return null;safe[key]=raw[key];}
            foreach(string key in new[]{"lastCloseOrigin","lastCloseOutcome","lastCloseErrorKind"}){
                string v=raw[key] as string;if(key=="lastCloseOrigin"){if(v!="none"&&v!="dispose"&&v!="reconfigure")return null;}
                else if(key=="lastCloseOutcome"){if(v!="not_attempted"&&v!="retained"&&v!="acknowledged")return null;}
                else if(v!="none"&&v!="api_error"&&v!="exception")return null;safe[key]=v;
            }
            foreach(string key in new[]{"captureMs","publicationCaptureMs","ownerAgeMs","queryAgeMs","closeMs","episodeElapsedMs","pendingAgeMs"}){
                object n=raw.Contains(key)?raw[key]:null;bool nullable=key=="closeMs"||key=="episodeElapsedMs"||key=="pendingAgeMs"||key=="queryAgeMs";
                if(n==null){if(!nullable)return null;}else if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"createdAtUtc","startedAtUtc","endedAtUtc","observedAtUtc","closeStartedAtUtc","closeEndedAtUtc","queryAcquiredAtUtc"}){
                object value=raw.Contains(key)?raw[key]:null;bool nullable=key=="closeStartedAtUtc"||key=="closeEndedAtUtc"||key=="queryAcquiredAtUtc";
                if(value==null){if(!nullable)return null;safe[key]=null;continue;}
                DateTime at;string text=value as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");
            }
            safe["workerQueueWaitMs"]=null;safe["uiApplicationMs"]=null;safe["layoutMs"]=null;return safe;
        }
        public static void NativeCounterOwnership(string transition,IDictionary raw){
            if(!enabled || (transition!="retained"&&transition!="summary"&&transition!="recovered"&&transition!="history"))return;
            // Read already-published scalars; no native query, path, reading,
            // original error, driver handle or provider identity is serialized.
            try{var safe=SafeNativeCounterOwnership(raw);if(safe==null)return;safe["transition"]=transition;safe["parentId"]=CurrentId;Event("native_counter_ownership",safe);}catch{}
        }
        static Dictionary<string,object> SafeGpuProbe(IDictionary raw){
            if(raw==null)return null;
            // Fixed provider-owner receipt only. Never serialize Process, task,
            // stdout/stderr, executable/device identity, readings or raw causes.
            var safe=new Dictionary<string,object>{{"nativeReleaseVerified",false},{"measurementAgeMs",null},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null}};
            Guid id;
            foreach(string key in new[]{"ownerId","callId","probeId"}){string value=raw[key] as string;if(!Guid.TryParseExact(value,"N",out id))return null;safe[key]=value;}
            var categories=new Dictionary<string,string[]>{
                {"origin",new[]{"sample","shutdown","module_remove"}},
                {"outcome",new[]{"absent","valid","partial","unsupported","malformed","nonzero","timeout","failed","cancelled","not_started","cleanup_pending","cleanup_returned"}},
                {"primaryOutcome",new[]{"none","absent","valid","partial","unsupported","malformed","nonzero","timeout","failed","cancelled","not_started"}},
                {"stage",new[]{"discovery","construction","launch","wait","output","parse","cleanup"}},
                {"error",new[]{"none","cancelled","access_denied","io","invalid_operation","other"}},
                {"cleanupError",new[]{"none","cancelled","access_denied","io","invalid_operation","other"}}};
            foreach(var pair in categories){string value=raw[pair.Key] as string;if(Array.IndexOf(pair.Value,value)<0)return null;safe[pair.Key]=value;}
            foreach(string key in new[]{"sequence","callingManagedThreadId","startedAtTicks","endedAtTicks","validFields","priorFields","resultFields"}){
                object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if(Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"])||Convert.ToInt64(safe["callingManagedThreadId"])==0||Convert.ToInt64(safe["sequence"])==0)return null;
            foreach(string key in new[]{"validFields","priorFields","resultFields"})if(Convert.ToInt64(safe[key])>4)return null;
            foreach(string key in new[]{"ownerAcquired","startRequested","startReturned","exitConfirmed","killAttempted","killReturned","disposeReturned","retained","streamsComplete","helperApplied"}){if(!(raw[key] is bool))return null;safe[key]=raw[key];}
            if((bool)safe["startReturned"]&&!(bool)safe["startRequested"]||(bool)safe["killReturned"]&&!(bool)safe["killAttempted"])return null;
            if(!(bool)safe["ownerAcquired"]&&((bool)safe["retained"]||(bool)safe["exitConfirmed"]||(bool)safe["disposeReturned"]))return null;
            string outcome=(string)safe["outcome"];long fields=Convert.ToInt64(safe["validFields"]);
            if(outcome=="valid"&&(!(bool)safe["helperApplied"]||fields!=4)||outcome=="partial"&&(!(bool)safe["helperApplied"]||fields<1||fields>3)||outcome=="unsupported"&&(!(bool)safe["helperApplied"]||fields!=0))return null;
            if(outcome=="cleanup_pending"&&!(bool)safe["retained"]||outcome=="cleanup_returned"&&((bool)safe["retained"]||!(bool)safe["disposeReturned"]||!(bool)safe["streamsComplete"]))return null;
            double measured=0;
            foreach(string key in new[]{"discoveryMs","launchMs","waitMs","outputMs","parseMs","cleanupMs","otherMs","elapsedMs"}){
                object n=raw[key];if(n==null){if(key=="elapsedMs"||key=="otherMs")return null;}else if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;
                if(n!=null&&key!="elapsedMs")measured+=(double)n;
            }
            if(Math.Abs(measured-(double)safe["elapsedMs"])>0.01)return null;
            foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string value=raw[key] as string;if(!DateTime.TryParseExact(value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            return safe;
        }
        public static void GpuProbe(string transition,IDictionary raw){
            if(!enabled||(transition!="changed"&&transition!="summary"))return;
            try{var safe=SafeGpuProbe(raw);if(safe==null)return;safe["transition"]=transition;safe["parentId"]=CurrentId;Event("gpu_probe",safe);}catch{}
        }
        static Dictionary<string,object> SafeSensorOwnership(IDictionary raw){
            if(raw==null)return null;Guid id;string owner=raw.Contains("ownerId")?raw["ownerId"] as string:null;if(!Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"ownerId",owner},{"nativeReleaseVerified",false},{"providerHealth","not_assessed"}};
            foreach(string key in new[]{"acquiredReferences","closeAttempts","closeFailures","closeReturned","removedReferences","failureEpisodes","recoveries","computerReferences","legacyReferences","ownerManagedThreadId","callingManagedThreadId","observedAtTicks"}){
                object n=raw.Contains(key)?raw[key]:null;if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"computerCleanupPending","legacyCleanupPending"}){if(!raw.Contains(key)||!(raw[key] is bool))return null;safe[key]=raw[key];}
            foreach(string key in new[]{"lastSlot","lastOrigin","lastOutcome","lastError","primaryError","computerPendingError","legacyPendingError"}){
                if(key.EndsWith("PendingError",StringComparison.Ordinal) && !raw.Contains(key))continue;
                string value=raw.Contains(key)?raw[key] as string:null;
                string choices=key=="lastSlot"?"|none|computer|legacy|":key=="lastOrigin"?"|none|retry|legacy_sample|no_readings|sample_failure|shutdown|module_remove|":key=="lastOutcome"?"|not_attempted|retained|close_returned|":"|none|cancelled|access_denied|io|invalid_operation|other|";
                if(value==null||value.Contains("|")||choices.IndexOf("|"+value+"|",StringComparison.Ordinal)<0)return null;safe[key]=value;
            }
            foreach(string key in new[]{"captureMs","closeMs","episodeElapsedMs"}){
                object n=raw.Contains(key)?raw[key]:null;if(n==null){if(key=="captureMs")return null;}else if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"startedAtUtc","endedAtUtc","observedAtUtc"}){
                object value=raw.Contains(key)?raw[key]:null;if(value==null){if(key=="observedAtUtc")return null;safe[key]=null;continue;}
                DateTime at;string text=value as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");
            }
            safe["workerQueueWaitMs"]=null;safe["uiApplicationMs"]=null;safe["layoutMs"]=null;
            return safe;
        }
        // One scalar slot per active profile and consumer. No control, input,
        // exception or prepared frame is retained or passed to the recorder.
        public sealed class DashboardConsumers {
            sealed class Slot {
                internal readonly string Id=Guid.NewGuid().ToString("N");
                internal long Visits,Refused,Accepted,Recoveries,Requests,Coalesced,Dequeued,Retries,Silent,Window;
                internal int Notices;
                internal bool Blocked,Deferred,DeferredRecovery;
                internal string Last,LastRefusal;
                internal double? Wait;
            }
            readonly Dictionary<string,Dictionary<string,Slot>> profiles=
                new Dictionary<string,Dictionary<string,Slot>>(StringComparer.OrdinalIgnoreCase);
            readonly string worker;
            static readonly string[] reasons="accepted partial disabled shutdown missing_frame missing_owner owner_mismatch missing_record missing_frame_time future_frame stale_frame missing_record_time future_record stale_record producer_error culture_changed profile_changed session_changed input_changed expired invalid_view validation_failed projection_failed runtime_unavailable activity_unavailable".Split(' ');
            public DashboardConsumers(string owner){
                Guid id;worker=Guid.TryParse(owner,out id)?id.ToString("N"):null;
            }
            public void Prune(string[] keys){
                var live=new HashSet<string>(keys,StringComparer.OrdinalIgnoreCase);
                lock(profiles){
                    if(live.Count==0){profiles.Clear();return;}
                    foreach(string key in new List<string>(profiles.Keys))if(!live.Contains(key))profiles.Remove(key);
                }
            }
            Slot Get(string prefix,string kind){
                Dictionary<string,Slot> group;Slot slot;
                if(!profiles.TryGetValue(prefix,out group))profiles[prefix]=group=new Dictionary<string,Slot>();
                if(!group.TryGetValue(kind,out slot))group[kind]=slot=new Slot();
                return slot;
            }
            public void TimerWork(string prefix,long requested,bool retry){
                lock(profiles){
                    Slot slot=Get(prefix,"timer");
                    if(retry){slot.Retries++;return;}
                    slot.Dequeued++;
                    long ticks=Stopwatch.GetTimestamp()-requested;
                    slot.Wait=requested>1 && ticks>=0?(double?)(ticks*1000.0/Stopwatch.Frequency):null;
                }
            }
            static object Age(DateTime now,object stamp){
                return stamp is DateTime ? (object)(now-(DateTime)stamp).TotalSeconds : null;
            }
            public Dictionary<string,object> Observe(string prefix,string kind,string reason,DateTime now,object published,object prepared,long started,string request){
                if(String.IsNullOrEmpty(prefix)||Array.IndexOf(reasons,reason)<0||
                   (kind!="health"&&kind!="timer"&&kind!="badge"&&kind!="countdown"))return null;
                if(request!="added"&&request!="coalesced")request="none";
                Dictionary<string,object> row;
                if(!Monitor.TryEnter(profiles))return null;
                try{
                    Slot s=Get(prefix,kind);
                    long tick=Stopwatch.GetTimestamp();
                    bool ok=reason=="accepted"||reason=="partial";
                    bool recovered=ok&&s.Blocked,first=s.Last==null,changed=s.Last!=reason;
                    bool due=s.Window==0||(tick-s.Window)/(double)Stopwatch.Frequency>=30;
                    if(due){s.Window=tick;s.Notices=0;}
                    s.Visits++;
                    if(request=="added")s.Requests++;
                    if(request=="coalesced")s.Coalesced++;
                    if(ok)s.Accepted++;else{s.Refused++;s.LastRefusal=reason;}
                    if(recovered)s.Recoveries++;
                    string transition=recovered?"recovered":first?(ok?"initial":"refused"):
                        changed?(ok?"changed":s.Blocked?"changed":"refused"):"summary";
                    s.Blocked=!ok;s.Last=reason;
                    // Reserve a recovery notice even during alternating failures.
                    if(!changed && !(due&&(!ok||s.Deferred))){s.Silent++;return null;}
                    if(s.Notices>=(recovered?5:4)){
                        s.Silent++;s.Deferred=true;s.DeferredRecovery|=recovered;return null;
                    }
                    if(s.DeferredRecovery&&ok)transition="recovered";
                    s.Deferred=false;s.DeferredRecovery=false;
                    s.Notices++;
                    row=new Dictionary<string,object>{
                        {"ownerId",s.Id},{"workerOwnerId",worker},{"kind",kind},{"transition",transition},{"reason",reason},
                        {"lastRefusal",s.LastRefusal},{"accepted",ok},{"frameAgeSeconds",Age(now,published)},
                        {"recordAgeSeconds",Age(now,prepared)},{"visits",s.Visits},{"acceptedVisits",s.Accepted},
                        {"refusedVisits",s.Refused},{"recoveries",s.Recoveries},{"suppressedVisits",s.Silent},
                        {"request",request},{"requests",s.Requests},{"coalesced",s.Coalesced},{"dequeued",s.Dequeued},
                        {"requeued",s.Retries},{"lastDequeueWaitMs",s.Wait},
                        {"validationMs",started>0&&tick>=started?(object)((tick-started)*1000.0/Stopwatch.Frequency):null},
                        {"nativePaint","not_assessed"},{"parentId",CurrentId}};
                    s.Silent=0;
                }finally{Monitor.Exit(profiles);}
                if(enabled)Event("dashboard_consumer",row);
                return row;
            }
        }

        public static void PlayerObservation(IDictionary raw){
            if(!enabled || raw==null)return;
            try{
                var safe=new Dictionary<string,object>();
                var categories=new Dictionary<string,string[]>{
                    {"transition",new[]{"initial","changed","summary","recovered"}},
                    {"kind",new[]{"acquired","reused","stale","unknown_age","old_session","fallback","unavailable"}},
                    {"source",new[]{"unknown","live_log","telnet","rcon","rest","seven_log","minecraft_log","hytale_log","ProjectZomboidLog","7DaysToDieTelnet","HytaleWhoLog","MinecraftHeartbeat","PalworldRest","SatisfactoryLog","SatisfactoryApi"}},
                    {"pollResult",new[]{"not_polled","pending","success","transport_failed","parse_failed","invalid_count","read_failed","missing","empty","unmatched","invalid_roster","publication_failed"}},
                    {"correlation",new[]{"unknown","direct","request_window"}}
                };
                foreach(var pair in categories){
                    string value=raw[pair.Key] as string;
                    if(Array.IndexOf(pair.Value,value)<0)return;
                    safe[pair.Key]=value;
                }
                foreach(string key in new[]{"ownerId","requestId","observationId"}){
                    Guid id;string value=raw[key] as string;
                    if(!Guid.TryParseExact(value,"N",out id)){if(key=="ownerId")return;value=null;}
                    safe[key]=value;
                }
                foreach(string key in new[]{"available","trustedZero","observedZero","sessionKnown","throttled"}){
                    if(!(raw[key] is bool))return;safe[key]=raw[key];
                }
                foreach(string key in new[]{"ageSeconds","elapsedMs"}){
                    object value=raw[key];
                    safe[key]=value is double && (double)value>=0 && !Double.IsInfinity((double)value)?value:null;
                }
                object count=raw["count"],visits=raw["failedVisits"];
                safe["count"]=(bool)safe["available"] && count is int && (int)count>=0?count:null;
                safe["failedVisits"]=visits is long && (long)visits>=0?visits:null;
                DateTime stamp;string text=raw["observedUtc"] as string;
                safe["observedUtc"]=DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out stamp)&&stamp.Kind==DateTimeKind.Utc?text:null;
                Event("player_observation",safe);
            }catch{}
        }
        public static void MetricsCycleHealth(IDictionary raw){
            if(!enabled||raw==null)return;
            // Join only worker-validated scalar child evidence. This bridge
            // never probes providers or promotes legacy ready to health/paint.
            try{
                Guid id;var safe=new Dictionary<string,object>{{"parentId",CurrentId},{"providerHealthVerified",false},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null},{"cleanupMs",null}};
                foreach(string key in new[]{"ownerId","cycleId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return;safe[key]=text;}
                var categories=new Dictionary<string,string[]>{
                    {"transition",new[]{"initial","changed","summary"}},{"outcome",new[]{"completed","partial","unknown","failed","cancelled"}},
                    {"outerOutcome",new[]{"returned","failed","cancelled"}},{"stage",new[]{"cadence","capacity","overall","profile","status","returned"}},
                    {"overallStatus",new[]{"available","not_started","missing","stale","wrong_owner","wrong_thread","invalid"}},
                    {"profileStatus",new[]{"available","not_started","missing","stale","wrong_owner","wrong_thread","invalid"}},
                    {"capacityStatus",new[]{"available","not_published","invalid"}}};
                foreach(var pair in categories){string text=raw[pair.Key] as string;if(Array.IndexOf(pair.Value,text)<0)return;safe[pair.Key]=text;}
                foreach(string key in new[]{"sequence","startedAtTicks","endedAtTicks","callingManagedThreadId"}){object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;}
                if(Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"]))return;
                foreach(string key in new[]{"admitted","callsReturned","stopRequested","capacityRefreshed"}){if(!(raw[key] is bool))return;safe[key]=raw[key];}
                foreach(string key in new[]{"cadenceWaitMs","capacityMs","overallMs","profileMs","elapsedMs","executionMs","statusAndOtherMs","observationMs","overallAgeMs","profileAgeMs"}){
                    object n=raw[key];if(n==null){if(key=="elapsedMs"||key=="observationMs")return;safe[key]=null;continue;}
                    if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return;safe[key]=n;
                }
                if(!(bool)safe["admitted"]&&safe["executionMs"]!=null)return;
                foreach(string kind in new[]{"overall","profile"}){
                    bool available=(string)safe[kind+"Status"]=="available";
                    foreach(string suffix in new[]{"OwnerId","AttemptId","Outcome"}){
                        string key=kind+suffix,text=raw[key] as string;
                        if(!available){safe[key]=null;continue;}
                        if(suffix=="Outcome"){if(text!="completed"&&text!="partial"&&text!="failed"&&text!="cancelled")return;}
                        else if(!Guid.TryParseExact(text,"N",out id))return;safe[key]=text;
                    }
                    if(!available)safe[kind+"AgeMs"]=null;
                }
                string history=raw["overallHistoryOutcome"] as string;
                if((string)safe["overallStatus"]=="available"){
                    if(history!="not_attempted"&&history!="accepted"&&history!="refused"&&history!="failed")return;safe["overallHistoryOutcome"]=history;
                }else safe["overallHistoryOutcome"]=null;
                // Older workers omit these fields. Never infer measured zero
                // or a refusal reason from a missing child or cumulative totals.
                bool haveOverall=(string)safe["overallStatus"]=="available";
                string reason=haveOverall?raw["overallHistoryReason"] as string:null;
                safe["overallHistoryReason"]=Array.IndexOf(new[]{"accepted","expired","timeline_limit","out_of_order","invalid_input","not_attempted","unknown"},reason)>=0?reason:null;
                foreach(string key in new[]{"overallValidFields","overallStaleFields","overallBaselineFields","overallUnavailableFields"}){
                    object n=haveOverall?raw[key]:null;
                    safe[key]=(n is int||n is long)&&Convert.ToInt64(n)>=0?n:null;
                }
                foreach(string key in new[]{"overallCpuLastValidAgeSeconds","overallMemoryLastValidAgeSeconds","overallNetworkLastValidAgeSeconds","overallDiskLastValidAgeSeconds","overallHardwareLastValidAgeSeconds"}){
                    object n=haveOverall?raw[key]:null;
                    safe[key]=n is double&&(double)n>=0&&!Double.IsInfinity((double)n)?n:null;
                }
                foreach(string key in new[]{"overallFailedProviders","profileAccepted","profileRefused","profileHistoryFailed","profileSkippedDeleted","profileSkippedChanged","profileUnconsidered","capacityEntries","capacityFailedEntries"}){
                    bool available=key.StartsWith("overall")?(string)safe["overallStatus"]=="available":key.StartsWith("profile")?(string)safe["profileStatus"]=="available":(string)safe["capacityStatus"]=="available";
                    object n=raw[key];if(!available){safe[key]=null;continue;}
                    if(n==null&&key=="profileUnconsidered"){safe[key]=null;continue;}
                    if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;
                }
                foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[key] as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return;safe[key]=at.ToString("o");}
                Event("metrics_cycle_health",safe);
            }catch{} // Optional evidence cannot mask sampling or retained cleanup.
        }
        static Dictionary<string,object> SafeProfileHistoryReasons(IDictionary raw,IDictionary parent){
            try{
                if(raw==null)return null;var safe=new Dictionary<string,object>();
                string status=raw["status"] as string,ownerStatus=raw["ownerStatus"] as string;
                if(Array.IndexOf(new[]{"not_attempted","available","partial","unknown"},status)<0 || Array.IndexOf(new[]{"none","single","multiple"},ownerStatus)<0)return null;
                safe["status"]=status;safe["ownerStatus"]=ownerStatus;
                foreach(string key in new[]{"attempts","known","observed","unsupported","invalid","unobserved","accepted","expired","timelineLimit","outOfOrder","invalidInput","unexpectedFailure","unknownAccepted","unknownRefused","unknownFailed","lockMeasured","createdTimelines","overwritten","expiredSamples","expiredTimelines","referenceChanges","clockAdvances"}){
                    object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
                }
                long attempts=Convert.ToInt64(safe["attempts"]),known=Convert.ToInt64(safe["known"]),observed=Convert.ToInt64(safe["observed"]);
                if(attempts!=Convert.ToInt64(parent["historyAttempts"])||known>attempts||observed>attempts)return null;
                if(known!=Convert.ToInt64(safe["accepted"])+Convert.ToInt64(safe["expired"])+Convert.ToInt64(safe["timelineLimit"])+Convert.ToInt64(safe["outOfOrder"])+Convert.ToInt64(safe["invalidInput"])+Convert.ToInt64(safe["unexpectedFailure"]))return null;
                if(observed!=known+Convert.ToInt64(safe["unsupported"])+Convert.ToInt64(safe["invalid"]) || attempts!=observed+Convert.ToInt64(safe["unobserved"]))return null;
                if(Convert.ToInt64(parent["accepted"])!=Convert.ToInt64(safe["accepted"])+Convert.ToInt64(safe["unknownAccepted"]) || Convert.ToInt64(parent["refused"])!=Convert.ToInt64(safe["expired"])+Convert.ToInt64(safe["timelineLimit"])+Convert.ToInt64(safe["unknownRefused"]) || Convert.ToInt64(parent["historyFailed"])!=Convert.ToInt64(safe["outOfOrder"])+Convert.ToInt64(safe["invalidInput"])+Convert.ToInt64(safe["unexpectedFailure"])+Convert.ToInt64(safe["unknownFailed"]))return null;
                if(status!=(attempts==0?"not_attempted":known==attempts?"available":known>0?"partial":"unknown"))return null;
                long locks=Convert.ToInt64(safe["lockMeasured"]);if(locks>known)return null;
                foreach(string key in new[]{"createdTimelines","overwritten","referenceChanges","clockAdvances"})if(Convert.ToInt64(safe[key])>known)return null;
                foreach(string key in new[]{"nativeExecutionMs","knownCallMs","wrapperAndOtherMs","storeLockWaitMs","storeExecutionMs","aggregationMs"}){
                    object n=raw[key];bool required=key=="aggregationMs"?attempts>0:(key=="storeLockWaitMs"||key=="storeExecutionMs")?locks>0:known>0;
                    if(!required){if(n!=null)return null;safe[key]=null;continue;}
                    if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;
                }
                if(known>0 && ((double)safe["nativeExecutionMs"]>(double)safe["knownCallMs"]+0.000001 || Math.Abs((double)safe["knownCallMs"]-(double)safe["nativeExecutionMs"]-(double)safe["wrapperAndOtherMs"])>0.000001))return null;
                if(locks>0 && (double)safe["storeLockWaitMs"]+(double)safe["storeExecutionMs"]>(double)safe["nativeExecutionMs"]+0.000001)return null;
                Guid id;string owner=raw["ownerId"] as string;
                if(ownerStatus=="single"){if(known==0||!Guid.TryParseExact(owner,"N",out id))return null;safe["ownerId"]=owner;}
                else{if(owner!=null || (known==0?ownerStatus!="none":known<2||ownerStatus!="multiple"))return null;safe["ownerId"]=null;}
                foreach(string key in new[]{"firstAttemptId","lastAttemptId"}){object n=raw[key];if(known==0){if(n!=null)return null;safe[key]=null;}else{if(!Guid.TryParseExact(n as string,"N",out id))return null;safe[key]=n;}}
                foreach(string key in new[]{"firstStartedAtTicks","lastEndedAtTicks"}){object n=raw[key];if(known==0){if(n!=null)return null;safe[key]=null;}else{if(!(n is long||n is int)||Convert.ToInt64(n)<0)return null;safe[key]=n;}}
                if(known>0 && (Convert.ToInt64(safe["firstStartedAtTicks"])<Convert.ToInt64(parent["startedAtTicks"]) || Convert.ToInt64(safe["lastEndedAtTicks"])>Convert.ToInt64(parent["endedAtTicks"]) || Convert.ToInt64(safe["firstStartedAtTicks"])>Convert.ToInt64(safe["lastEndedAtTicks"])))return null;
                foreach(string key in new[]{"firstStartedAtUtc","lastEndedAtUtc"}){object n=raw[key];if(known==0){if(n!=null)return null;safe[key]=null;}else{DateTime at;if(!DateTime.TryParseExact(n as string,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=n;}}
                return safe;
            }catch{return null;}
        }
        public static void ProfileMetricsHealth(IDictionary raw){
            if(!enabled || raw==null)return;
            // The profile worker publishes scalar copies. Never inspect roots,
            // processes, disk details, sample payloads or exception messages.
            try{
                Guid id;var safe=new Dictionary<string,object>{{"parentId",CurrentId},{"providerHealthVerified",false},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null},{"cleanupMs",null}};
                foreach(string key in new[]{"ownerId","attemptId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return;safe[key]=text;}
                string transition=raw["transition"] as string,outcome=raw["outcome"] as string,stage=raw["stage"] as string,topology=raw["topologyOutcome"] as string,disk=raw["diskOutcome"] as string;
                if(transition!="initial"&&transition!="changed"&&transition!="summary")return;
                if(outcome!="completed"&&outcome!="partial"&&outcome!="cancelled"&&outcome!="failed")return;
                if(stage!="roots"&&stage!="topology"&&stage!="priority"&&stage!="conversion"&&stage!="disk"&&stage!="publication"&&stage!="status"&&stage!="returned")return;
                if(topology!="not_needed"&&topology!="returned"&&topology!="failed")return;
                if(disk!="not_requested"&&disk!="returned"&&disk!="failed")return;
                safe["transition"]=transition;safe["outcome"]=outcome;safe["stage"]=stage;safe["topologyOutcome"]=topology;safe["diskOutcome"]=disk;
                if(!(raw["qualitiesKnown"] is bool))return;bool known=(bool)raw["qualitiesKnown"];safe["qualitiesKnown"]=known;
                object condition=raw["legacyIncompleteCondition"];if(condition!=null&&!(condition is bool))return;safe["legacyIncompleteCondition"]=condition;
                foreach(string key in new[]{"sequence","startedAtTicks","endedAtTicks","callingManagedThreadId","considered","accepted","refused","skippedDeleted","skippedChanged","historyAttempts","historyFailed","undecided"}){
                    object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;
                }
                foreach(string key in new[]{"rootsCaptured","samplesProduced","samplesForPublication","unconsidered"}){
                    object n=raw[key];if(n==null){safe[key]=null;continue;}if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;
                }
                foreach(string key in new[]{"fields","validFields","staleFields","baselineFields","unavailableFields","stoppedFields","ambiguousFields","diskUnavailableFields","nonDiskUnavailableProfiles","ambiguousProfiles","baselineProfiles","stoppedProfiles","staleProfiles"}){
                    object n=raw[key];if(!known){if(n!=null)return;safe[key]=null;continue;}if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;
                }
                if(Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"]))return;
                if(Convert.ToInt64(safe["historyAttempts"])!=Convert.ToInt64(safe["accepted"])+Convert.ToInt64(safe["refused"])+Convert.ToInt64(safe["historyFailed"]))return;
                if(Convert.ToInt64(safe["considered"])!=Convert.ToInt64(safe["skippedDeleted"])+Convert.ToInt64(safe["skippedChanged"])+Convert.ToInt64(safe["historyAttempts"])+Convert.ToInt64(safe["undecided"]))return;
                if(safe["samplesForPublication"]!=null&&(safe["unconsidered"]==null||Convert.ToInt64(safe["samplesForPublication"])!=Convert.ToInt64(safe["considered"])+Convert.ToInt64(safe["unconsidered"])))return;
                if(known&&Convert.ToInt64(safe["fields"])!=Convert.ToInt64(safe["validFields"])+Convert.ToInt64(safe["staleFields"])+Convert.ToInt64(safe["baselineFields"])+Convert.ToInt64(safe["unavailableFields"])+Convert.ToInt64(safe["stoppedFields"])+Convert.ToInt64(safe["ambiguousFields"]))return;
                foreach(string key in new[]{"executionMs","observationMs","rootsMs","topologyMs","priorityMs","conversionMs","diskMs","publicationMs","historyMs","cpuLastValidAgeSeconds","memoryLastValidAgeSeconds","ioLastValidAgeSeconds","diskLastValidAgeSeconds"}){
                    object n=raw[key];if(n==null){if(key=="executionMs"||key=="observationMs")return;safe[key]=null;continue;}if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return;safe[key]=n;
                }
                foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[key] as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return;safe[key]=at.ToString("o");}
                var reasons=SafeProfileHistoryReasons(raw["historyReasons"] as IDictionary,raw);
                safe["historyReasons"]=reasons;safe["historyReasonsStatus"]=reasons==null?"unavailable":reasons["status"];
                Event("profile_metrics_health",safe);
            }catch{} // A rejected observation cannot retry history or replace its cause.
        }
        // Optional native receipt: match this producer call's monotonic/thread
        // boundaries, then copy reviewed scalars. No history query or global
        // counter subtraction is allowed to reconstruct a missing receipt.
        static Dictionary<string,object> SafeHistoryAdmission(IDictionary raw,IDictionary parent){
            try{
                if(raw==null || (raw["status"] as string)!="available")return null;var safe=new Dictionary<string,object>{{"status","available"}};Guid id;
                foreach(string key in new[]{"ownerId","attemptId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return null;safe[key]=text;}
                string reason=raw["reason"] as string,phase=raw["phase"] as string,error=raw["errorType"] as string;
                if(Array.IndexOf(new[]{"accepted","expired","timeline_limit","out_of_order","invalid_input","unexpected_failure"},reason)<0)return null;
                if(Array.IndexOf(new[]{"validation","lock_wait","advance","admission"},phase)<0 || Array.IndexOf(new[]{"none","argument","cancelled","other"},error)<0)return null;
                safe["reason"]=reason;safe["phase"]=phase;safe["errorType"]=error;
                foreach(string key in new[]{"startedAtTicks","endedAtTicks","callingManagedThreadId"}){object n=raw[key];if(!(n is long||n is int)||Convert.ToInt64(n)<0)return null;safe[key]=n;}
                if(Convert.ToInt64(safe["startedAtTicks"])<Convert.ToInt64(parent["startedAtTicks"]) || Convert.ToInt64(safe["endedAtTicks"])>Convert.ToInt64(parent["endedAtTicks"]) || Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"]) || Convert.ToInt32(safe["callingManagedThreadId"])!=Convert.ToInt32(parent["callingManagedThreadId"]))return null;
                foreach(string key in new[]{"accepted","retainedReferencesChanged","clockAdvanced","overwritten","createdTimeline"}){object n=raw[key];if(n!=null && !(n is bool))return null;safe[key]=n;}
                if(!(raw["advanceReturned"] is bool))return null;safe["advanceReturned"]=raw["advanceReturned"];
                string history=parent["historyOutcome"] as string;
                if(reason=="accepted"?(!(safe["accepted"] is bool)||!(bool)safe["accepted"]||history!="accepted"):(reason=="expired"||reason=="timeline_limit")?(!(safe["accepted"] is bool)||(bool)safe["accepted"]||history!="refused"):(safe["accepted"]!=null||history!="failed"))return null;
                foreach(string key in new[]{"timelinesAtDecision","expiredSamples","expiredTimelines"}){object n=raw[key];if(n!=null && (!(n is int||n is long)||Convert.ToInt64(n)<0))return null;safe[key]=n;}
                foreach(string key in new[]{"executionMs","storeLockWaitMs","storeExecutionMs","sampleAgeAtAdvanceSeconds"}){object n=raw[key];if(n==null && key!="executionMs"){safe[key]=null;continue;}if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;}
                foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[key] as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=text;}
                bool decision=reason=="accepted"||reason=="expired"||reason=="timeline_limit"||reason=="out_of_order";
                if(decision && (phase!="admission"||!(bool)safe["advanceReturned"]||safe["sampleAgeAtAdvanceSeconds"]==null))return null;
                if(reason=="invalid_input" && (phase!="validation"||(bool)safe["advanceReturned"]||safe["storeLockWaitMs"]!=null||safe["storeExecutionMs"]!=null))return null;
                if((reason=="accepted"||reason=="expired"||reason=="timeline_limit") && error!="none")return null;
                if((reason=="out_of_order"||reason=="invalid_input") && error!="argument")return null;
                if((safe["storeLockWaitMs"]==null)!=(safe["storeExecutionMs"]==null))return null;
                if(safe["storeLockWaitMs"]!=null && (double)safe["storeLockWaitMs"]+(double)safe["storeExecutionMs"]>(double)safe["executionMs"]+0.000001)return null;
                return safe;
            }catch{return null;}
        }
        static Dictionary<string,object> SafeHardwareCache(IDictionary raw){
            if(raw==null)return null;Guid id;
            var safe=new Dictionary<string,object>{{"measurementAgeMs",null},{"providerHealthVerified",false},{"currentHelperOwnership","not_assessed"},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null},{"cleanupMs",null}};
            foreach(string key in new[]{"ownerId","overallAttemptId"}){string value=raw[key] as string;if(!Guid.TryParseExact(value,"N",out id))return null;safe[key]=value;}
            var categories=new Dictionary<string,string[]>{
                {"decision",new[]{"refreshed","reused"}},{"association",new[]{"same_snapshot","no_snapshot","snapshot_changed","unobserved"}},
                {"refreshOutcome",new[]{"returned","failed","unknown"}},{"historyOutcome",new[]{"not_attempted","accepted","refused","failed"}},
                {"overallOutcome",new[]{"completed","partial","cancelled","failed"}},
                {"probeStatus",new[]{"available","missing","invalid","outside_call","wrong_thread","wrong_owner","owner_unknown","not_linked"}},
                {"cpuTemperatureQuality",new[]{"valid","stale","unavailable","baseline","stopped","ambiguous","not_prepared"}}};
            foreach(var pair in categories){string value=raw[pair.Key] as string;if(Array.IndexOf(pair.Value,value)<0)return null;safe[pair.Key]=value;}
            string transition=raw["transition"] as string;if(transition!=null&&transition!="initial"&&transition!="changed"&&transition!="summary")return null;safe["transition"]=transition;
            foreach(string key in new[]{"sequence","refreshes","reuses","callingManagedThreadId","startedAtTicks","endedAtTicks","observedAtTicks","gpuValid","gpuStale","gpuUnavailable"}){object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;}
            long start=Convert.ToInt64(safe["startedAtTicks"]),end=Convert.ToInt64(safe["endedAtTicks"]),observed=Convert.ToInt64(safe["observedAtTicks"]);
            if(start>end||end>observed||Convert.ToInt64(safe["callingManagedThreadId"])<1||Convert.ToInt64(safe["sequence"])<1||Convert.ToInt64(safe["refreshes"])+Convert.ToInt64(safe["reuses"])!=Convert.ToInt64(safe["sequence"]))return null;
            if(Convert.ToInt64(safe["gpuValid"])+Convert.ToInt64(safe["gpuStale"])+Convert.ToInt64(safe["gpuUnavailable"])!=4)return null;
            bool snapshot=(string)safe["association"]=="same_snapshot",known=snapshot||(string)safe["association"]=="no_snapshot",probe=(string)safe["probeStatus"]=="available";
            if(snapshot&&(string)safe["refreshOutcome"]!="returned"||known&&!snapshot&&(string)safe["refreshOutcome"]!="failed"||!known&&(string)safe["refreshOutcome"]!="unknown"||probe&&!snapshot)return null;
            foreach(string key in new[]{"refreshId","cacheId","probeOwnerId","probeCallId","probeId"}){
                bool required=key=="refreshId"?known:key=="cacheId"?snapshot:probe;object n=raw[key];if(!required){if(n!=null)return null;safe[key]=null;continue;}
                string value=n as string;if(!Guid.TryParseExact(value,"N",out id))return null;safe[key]=value;
            }
            foreach(string key in new[]{"refreshStartedAtTicks","refreshEndedAtTicks","probeStartedAtTicks","probeEndedAtTicks"}){
                bool required=key.StartsWith("refresh",StringComparison.Ordinal)?known:probe;object n=raw[key];if(!required){if(n!=null)return null;safe[key]=null;continue;}
                if(!(n is int||n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if(known){long a=Convert.ToInt64(safe["refreshStartedAtTicks"]),z=Convert.ToInt64(safe["refreshEndedAtTicks"]);if(a>z||z>end)return null;if((string)safe["decision"]=="refreshed"&&(a<start||z>end))return null;
                if(probe&&(Convert.ToInt64(safe["probeStartedAtTicks"])<a||Convert.ToInt64(safe["probeEndedAtTicks"])>z||Convert.ToInt64(safe["probeStartedAtTicks"])>Convert.ToInt64(safe["probeEndedAtTicks"])))return null;}
            foreach(string key in new[]{"attemptAgeMs","cacheAgeMs","lastRefreshCallMs","thisRefreshCallMs","cachePhaseMs","preparationAndOtherMs","observationMs"}){
                object n=raw[key];bool required=key=="attemptAgeMs"||key=="lastRefreshCallMs"?known:key=="cacheAgeMs"?snapshot:key!="thisRefreshCallMs";
                if(n==null){if(required)return null;safe[key]=null;continue;}if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;
                if(!required&&key!="thisRefreshCallMs")return null;safe[key]=n;
            }
            if((string)safe["decision"]=="reused"&&safe["thisRefreshCallMs"]!=null)return null;
            if(Math.Abs((double)safe["cachePhaseMs"]-((double)safe["preparationAndOtherMs"]+(safe["thisRefreshCallMs"]==null?0:(double)safe["thisRefreshCallMs"])))>0.01)return null;
            if(Math.Abs((end-start)*1000.0/Stopwatch.Frequency-(double)safe["cachePhaseMs"])>0.01)return null;
            if(known){double age=(observed-Convert.ToInt64(safe["refreshEndedAtTicks"]))*1000.0/Stopwatch.Frequency;if(Math.Abs(age-(double)safe["attemptAgeMs"])>0.01||snapshot&&Math.Abs(age-(double)safe["cacheAgeMs"])>0.01)return null;}
            foreach(string key in new[]{"startedAtUtc","endedAtUtc","observedAtUtc","refreshStartedAtUtc","refreshEndedAtUtc"}){object n=raw[key];if(key.StartsWith("refresh",StringComparison.Ordinal)&&!known){if(n!=null)return null;safe[key]=null;continue;}DateTime at;string value=n as string;if(!DateTime.TryParseExact(value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            foreach(string key in new[]{"probeRetainedAtReturn","probeApplied"}){object n=raw[key];if(!probe){if(n!=null)return null;safe[key]=null;}else{if(!(n is bool))return null;safe[key]=n;}}
            string outcome=raw["probeOutcome"] as string;if(!probe){if(raw["probeOutcome"]!=null)return null;safe["probeOutcome"]=null;}else{if(Array.IndexOf(new[]{"absent","valid","partial","unsupported","malformed","nonzero","timeout","failed","cancelled","not_started","cleanup_pending","cleanup_returned"},outcome)<0)return null;safe["probeOutcome"]=outcome;}
            return safe;
        }
        public static void HardwareCache(IDictionary raw){
            if(!enabled||raw==null)return;
            try{var safe=SafeHardwareCache(raw);if(safe==null||safe["transition"]==null)return;safe["parentId"]=CurrentId;Event("hardware_cache",safe);}catch{}
        }
        public static void OverallMetricsHealth(IDictionary raw){
            if(!enabled || raw==null)return;
            // Worker-owned facts only. Do not inspect provider objects, history
            // counters or graph state, and never copy arbitrary source keys.
            try{
                Guid id;
                var safe=new Dictionary<string,object>{{"parentId",CurrentId},{"providerHealthVerified",false},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null},{"cleanupMs",null}};
                foreach(string key in new[]{"ownerId","attemptId"}){string text=raw[key] as string;if(!Guid.TryParseExact(text,"N",out id))return;safe[key]=text;}
                string transition=raw["transition"] as string,outcome=raw["outcome"] as string,stage=raw["stage"] as string,history=raw["historyOutcome"] as string;
                if(transition!="initial"&&transition!="changed"&&transition!="summary")return;
                if(outcome!="completed"&&outcome!="partial"&&outcome!="cancelled"&&outcome!="failed")return;
                if(stage!="providers"&&stage!="history"&&stage!="publication"&&stage!="returned")return;
                if(history!="not_attempted"&&history!="accepted"&&history!="refused"&&history!="failed")return;
                safe["transition"]=transition;safe["outcome"]=outcome;safe["stage"]=stage;safe["historyOutcome"]=history;
                foreach(string key in new[]{"sequence","startedAtTicks","endedAtTicks","callingManagedThreadId","fields","failedProviders","validFields","staleFields","baselineFields","unavailableFields","stoppedFields","ambiguousFields"}){
                    object n=raw[key];if(!(n is int||n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;
                }
                if(Convert.ToInt64(safe["endedAtTicks"])<Convert.ToInt64(safe["startedAtTicks"]))return;
                foreach(string key in new[]{"executionMs","providerMs","historyMs","cpuLastValidAgeSeconds","memoryLastValidAgeSeconds","networkLastValidAgeSeconds","diskLastValidAgeSeconds","hardwareLastValidAgeSeconds"}){
                    object n=raw[key];if(n==null){if(key=="executionMs"||key=="providerMs")return;safe[key]=null;continue;}
                    if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return;safe[key]=n;
                }
                foreach(string key in new[]{"failedCPU","failedRAM","failedNetwork","failedDisk","failedHardware","failedNativeCPU","failedNativeDisk","failedNativeCounters"}){if(!(raw[key] is bool))return;safe[key]=raw[key];}
                foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string text=raw[key] as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return;safe[key]=at.ToString("o");}
                var admission=SafeHistoryAdmission(raw["historyAdmission"] as IDictionary,raw);
                safe["historyAdmission"]=admission;safe["historyReason"]=admission!=null?admission["reason"]:(history=="not_attempted"?"not_attempted":"unknown");
                safe["historyObserverAndWrapperMs"]=admission!=null && safe["historyMs"] is double?SafeCleanupDuration(Math.Max(0.0,(double)safe["historyMs"]-(double)admission["executionMs"])):null;
                Event("overall_metrics_health",safe);
            }catch{} // Optional evidence cannot change admission or original errors.
        }
        public static void MetricsProviderCleanup(IDictionary raw){
            if(!enabled || raw==null)return;
            try{
                Guid id;string owner=raw["ownerId"] as string,transition=raw["transition"] as string;
                if(!Guid.TryParseExact(owner,"N",out id)||(transition!="started" && transition!="waiting" && transition!="returned"))return;
                var safe=new Dictionary<string,object>{{"ownerId",owner},{"transition",transition},{"parentId",CurrentId},{"nativeReleaseVerified",false},{"workerQueueWaitMs",null},{"uiApplicationMs",null},{"layoutMs",null}};
                foreach(string key in new[]{"passes","callingManagedThreadId"}){object n=raw[key];if(!(n is int || n is long)||Convert.ToInt64(n)<0)return;safe[key]=n;}
                foreach(string key in new[]{"executionMs","elapsedMs","retryWaitAndOtherMs"}){object n=raw[key];if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return;safe[key]=n;}
                foreach(string key in new[]{"counterCloseReturned","sensorCloseReturned"}){if(!(raw[key] is bool))return;safe[key]=raw[key];}
                foreach(string key in new[]{"startedAtUtc","observedAtUtc"}){DateTime at;string text=raw[key] as string;if(text==null||!DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return;safe[key]=at.ToString("o");}
                Event("metrics_provider_cleanup",safe);
            }catch{} // Evidence cannot replay provider cleanup or mask its cause.
        }
        public static void SensorOwnership(string transition,IDictionary raw){
            if(!enabled || (transition!="failed" && transition!="summary" && transition!="recovered" && transition!="removal_unconfirmed"))return;
            // The worker supplies an immutable scalar frame; this method never
            // probes or closes hardware, nor exposes raw provider exceptions.
            try{var safe=SafeSensorOwnership(raw);if(safe==null)return;safe["transition"]=transition;safe["parentId"]=CurrentId;Event("sensor_ownership",safe);}catch{}
        }
        public static void LaunchCacheDecision(string decision,long count,string owner,int? entries){
            if(!enabled)return;
            switch(decision){case "catalog-cache-reset":case "entries-pruned":case "prepared-entry-invalidated":case "fallback-parse-start":case "fallback-parse-ready":case "fallback-parse-failed":case "warm-entries-reused":case "result-rejected-owner-or-outcome":case "result-rejected-catalog":case "result-entries-accepted":case "result-entries-stale":case "dirty-editor-preserved":case "editor-rebuild":case "request-missing-entries":case "request-admitted":case "request-refused":case "request-discarded":break;default:return;}
            // Fixed decisions and scalar counts only. Caller observation is not
            // proof that queued work ran, an editor applied, or memory released.
            try{Guid id;bool bound=Guid.TryParseExact(owner,"N",out id);Event("launch_cache_decision",new Dictionary<string,object>{{"decision",decision},{"itemCount",Math.Max(0,count)},{"cacheEntries",entries.HasValue && entries.Value>=0?(object)entries.Value:null},
                {"ownerId",bound?owner:null},{"ownerStatus",bound?"bound":"not_bound"},{"observedAtUtc",DateTime.UtcNow.ToString("o")},{"callingManagedThreadId",Thread.CurrentThread.ManagedThreadId},{"parentId",CurrentId},
                {"workerQueueWaitMs",null},{"executionMs",null},{"uiApplicationMs",null}});}catch{} // Optional REC cannot change the cache operation outcome.
        }
        static Dictionary<string,object> SafeGuiCaches(IDictionary raw){
            if(raw==null || !raw.Contains("status"))return null;string status=raw["status"] as string;if(status!="available" && status!="partial")return null;
            var safe=new Dictionary<string,object>{{"status",status},{"entryCapacity",null}};
            // Older GUI providers may lack bundled catalog or scan counts.
            // Preserve unavailable counts as unknown without losing other caches.
            foreach(string key in new[]{"minecraftBundledRows","hytaleBundledRows","pzCatalogScanCompleteness"}){
                object n=raw.Contains(key)?raw[key]:null;
                safe[key]=(n is int || n is long) && Convert.ToInt64(n)>=0?n:null;
            }
            foreach(string key in new[]{"dashboardCards","commandWindows","configWindows","hytaleWindows","pzAssetIndices","pzImportedImages","pzItemCatalogs","pzVehicleCatalogs","launchEntries","launchCatalogReferences","dashboardCardsReferences","commandWindowsReferences","configWindowsReferences","hytaleWindowsReferences","pzAssetIndicesReferences","pzImportedImagesReferences","pzItemCatalogsReferences","pzVehicleCatalogsReferences","launchCacheReferences","launchPendingReferences","unknownFields"}){
                if(!raw.Contains(key))return null;object n=raw[key];bool nullable=key=="launchCatalogReferences" || (!key.EndsWith("References",StringComparison.Ordinal) && key!="unknownFields");
                if(n==null){if(!nullable || status!="partial")return null;}else if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if((Convert.ToInt64(safe["unknownFields"])>0)!=(status=="partial"))return null;
            if(!raw.Contains("captureMs"))return null;object cost=raw["captureMs"];if(!(cost is double)||Double.IsNaN((double)cost)||Double.IsInfinity((double)cost)||(double)cost<0)return null;safe["captureMs"]=cost;
            foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string value=raw.Contains(key)?raw[key] as string:null;
                if(value==null || !DateTime.TryParseExact(value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            return safe;
        }
        static Dictionary<string,object> SafeProfileRetention(IDictionary raw){
            if(raw==null || !raw.Contains("status"))return null;string status=raw["status"] as string;if(status!="available" && status!="partial")return null;
            Guid id;string owner=raw.Contains("ownerId")?raw["ownerId"] as string:null;if(!Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"status",status},{"ownerId",owner}};
            foreach(string key in new[]{"ownerManagedThreadId","callingManagedThreadId","unknownFields","editorModelReferences","editorBaselineReferences","closeApprovalReferences","layoutSnapshotReferences","creationFormReferences","editorModelEntries","editorBaselineEntries","closeApprovalEntries","profileFieldEntries","layoutFieldEntries","creationOperationReferences","creationResetCallbacks","creationDraftGuards","creationBaselineEntries","creationDiscardEntries","creationDeferredHandlers"}){
                if(!raw.Contains(key))return null;object n=raw[key];bool nullable=key.EndsWith("Entries",StringComparison.Ordinal)||key=="creationOperationReferences"||key=="creationResetCallbacks"||key=="creationDraftGuards"||key=="creationDeferredHandlers";
                if(n==null){if(!nullable || status!="partial")return null;}else if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            if((Convert.ToInt64(safe["unknownFields"])>0)!=(status=="partial"))return null;
            foreach(string key in new[]{"creationFormDisposed","creationPending","creationCreated"}){if(!raw.Contains(key))return null;object flag=raw[key];if(flag!=null && !(flag is bool))return null;safe[key]=flag;}
            if(!raw.Contains("captureMs"))return null;object cost=raw["captureMs"];if(!(cost is double)||Double.IsNaN((double)cost)||Double.IsInfinity((double)cost)||(double)cost<0)return null;safe["captureMs"]=cost;
            foreach(string key in new[]{"startedAtUtc","endedAtUtc"}){DateTime at;string value=raw.Contains(key)?raw[key] as string:null;
                if(value==null || !DateTime.TryParseExact(value,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            object caches=raw.Contains("guiCaches")?raw["guiCaches"]:null;var cacheFacts=SafeGuiCaches(caches as IDictionary);
            safe["guiCaches"]=cacheFacts;safe["guiCacheSnapshotStatus"]=caches==null?"unsupported":cacheFacts==null?"invalid":cacheFacts["status"];
            return safe;
        }
        static Dictionary<string,object> SafeWorkspaceRetention(IDictionary raw){
            if(raw==null)return null;Guid id;string owner=raw["ownerId"] as string;if(!Guid.TryParseExact(owner,"N",out id))return null;
            var safe=new Dictionary<string,object>{{"ownerId",owner}};
            foreach(string key in new[]{"toolForms","disposedToolFormReferences","attachedPages","profilePageReferences","detachedProfilePages","scrollEntries","scrollEntriesRemoved","pendingNavigationReferences","activePageReferences","lastToolPageReferences","navigationCallbacks","draftGuards","draftBaselineEntries","draftApprovedDiscardEntries","draftDeferredHandlers","unknownDraftGuards","admissionFailures","removedToolPages","cleanupAttempts","cleanupFailures","cleanupReturned","ownerManagedThreadId","callingManagedThreadId"}){
                object n=raw[key];bool nullable=key=="draftBaselineEntries" || key=="draftApprovedDiscardEntries" || key=="draftDeferredHandlers";
                if(n==null){if(!nullable)return null;safe[key]=null;continue;}
                if(!(n is int || n is long)||Convert.ToInt64(n)<0)return null;safe[key]=n;
            }
            foreach(string key in new[]{"hostDisposed","disposing"}){if(!(raw[key] is bool))return null;safe[key]=raw[key];}
            safe["toolCapacity"]=null; // No artificial capacity is claimed for this host.
            string kind=raw["lastCleanupError"] as string;if(kind!="none" && kind!="cleanup_failed")return null;safe["lastCleanupError"]=kind;
            foreach(string key in new[]{"snapshotMs","cleanupMs"}){object n=raw[key];if(n==null){if(key=="snapshotMs")return null;safe[key]=null;continue;}if(!(n is double)||Double.IsNaN((double)n)||Double.IsInfinity((double)n)||(double)n<0)return null;safe[key]=n;}
            foreach(string key in new[]{"startedAtUtc","endedAtUtc","cleanupStartedAtUtc","cleanupEndedAtUtc"}){object value=raw[key];if(value==null){if(key=="startedAtUtc" || key=="endedAtUtc")return null;safe[key]=null;continue;}DateTime at;string text=value as string;
                if(text==null || !DateTime.TryParseExact(text,"o",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out at)||at.Kind!=DateTimeKind.Utc)return null;safe[key]=at.ToString("o");}
            // Older Workspace assemblies remain usable. Missing model detail is
            // explicitly unsupported; it must not erase their base owner counts.
            object models=raw.Contains("modelRetention")?raw["modelRetention"]:null;
            var modelFacts=SafeWorkspaceModels(models as IDictionary);safe["modelRetention"]=modelFacts;
            safe["modelRetentionSnapshotStatus"]=models==null?"unsupported":modelFacts==null?"invalid":modelFacts["status"];
            string profileStatus=raw.Contains("profileRetentionStatus")?raw["profileRetentionStatus"] as string:"unsupported";
            var profileRaw=raw.Contains("profileRetention")?raw["profileRetention"] as IDictionary:null;
            var profileFacts=SafeProfileRetention(profileRaw);
            if(profileStatus=="returned")profileStatus=profileFacts!=null?(string)profileFacts["status"]:profileRaw!=null && profileRaw.Contains("status") && (profileRaw["status"] as string)=="wrong_thread"?"wrong_thread":"invalid";
            if(profileStatus!="available" && profileStatus!="partial" && profileStatus!="unbound" && profileStatus!="failed" && profileStatus!="wrong_thread" && profileStatus!="reentrant" && profileStatus!="unsupported")profileStatus="invalid";
            safe["profileRetention"]=profileStatus=="available" || profileStatus=="partial"?profileFacts:null;
            safe["profileRetentionSnapshotStatus"]=profileStatus;
            object callbacks=raw.Contains("profileSnapshotCallbacks")?raw["profileSnapshotCallbacks"]:null;
            safe["profileSnapshotCallbacks"]=callbacks is int && ((int)callbacks==0 || (int)callbacks==1)?callbacks:null;
            return safe;
        }
        static void ObserveWorkspaceRetentionHealth(Dictionary<string,object> facts,long now){
            if(facts==null)return; // Absent/old/failed observation cannot recover ownership.
            string owner=(string)facts["ownerId"];long failures=Convert.ToInt64(facts["cleanupFailures"]);
            bool disposed=(bool)facts["hostDisposed"],blocked=failures>0 && !disposed;
            if(owner!=workspaceRetentionOwner){workspaceRetentionOwner=owner;workspaceRetentionBlocked=false;workspaceRetentionFailuresSeen=0;workspaceRetentionLastNotice=0;}
            string transition=null;bool due=workspaceRetentionLastNotice==0 || Ms(now-workspaceRetentionLastNotice)>=30000;
            if(blocked && !workspaceRetentionBlocked)transition="retained";
            else if(disposed && workspaceRetentionBlocked)transition="recovered";
            else if(disposed && failures>workspaceRetentionFailuresSeen)transition="history_returned";
            else if(blocked && due)transition="summary";
            workspaceRetentionBlocked=blocked;workspaceRetentionFailuresSeen=failures;
            if(transition==null)return;workspaceRetentionLastNotice=now;
            // The UI snapshot owns this bounded publication; native Dispose and
            // admission do not log or call back into PowerShell. Advance first.
            if(DebugLoggingEnabled)ActionLog("ECC observed Workspace cleanup "+transition+" on its UI snapshot caller: "+facts["toolForms"]+" tool-form references, "+facts["detachedProfilePages"]+" detached profile pages, "+facts["scrollEntries"]+" viewport entries and "+facts["draftGuards"]+" native draft guards remain in the existing host. "+facts["cleanupAttempts"]+" disposal attempts, "+facts["cleanupFailures"]+" failures and "+facts["cleanupReturned"]+" returned calls are separate; disposed="+disposed+". A missing host is not release proof, and disposed managed controls do not certify physical memory release. Snapshot took "+Convert.ToDouble(facts["snapshotMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms; native cleanup time is "+(facts["cleanupMs"]==null?"unknown":Convert.ToDouble(facts["cleanupMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture))+"ms. "+WorkspaceModelDescription(facts),false,true);
            var record=new Dictionary<string,object>(facts);record["transition"]=transition;record["parentId"]=CurrentId;Event("workspace_retention_health",record);
        }
        static string WorkspaceModelDescription(Dictionary<string,object> facts){
            var models=facts["modelRetention"] as Dictionary<string,object>;if(models==null)return "Config/Hytale model ownership detail is "+facts["modelRetentionSnapshotStatus"]+"; base Workspace counts remain separate.";
            return "Known tool tags retain "+models["configEditors"]+" Config editors and "+models["hytaleManagers"]+" Hytale managers. Config value entries="+ModelCountText(models,"configValueEntries")+", saved-text characters="+ModelCountText(models,"configOriginalChars")+", model references="+ModelCountText(models,"configModels")+", retired row controls="+ModelCountText(models,"configRetiredControls")+"; Hytale draft entries="+ModelCountText(models,"hytaleDraftEntries")+" and operation references="+ModelCountText(models,"hytaleOperationReferences")+". Model observation is "+models["status"]+" and took "+Convert.ToDouble(models["captureMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms on the existing UI snapshot caller. Closed flags, pending entries and retained operation references do not confirm saving, application or release. "+ProfileRetentionDescription(facts);
        }
        static string ProfileRetentionDescription(Dictionary<string,object> facts){
            var profile=facts["profileRetention"] as Dictionary<string,object>;if(profile==null)return "GUI profile/creation ownership observation is "+facts["profileRetentionSnapshotStatus"]+".";
            return "The GUI retains "+ModelCountText(profile,"editorModelEntries")+" editable-profile fields, "+ModelCountText(profile,"editorBaselineEntries")+" baseline fields, "+ModelCountText(profile,"closeApprovalReferences")+" discard approvals and "+ModelCountText(profile,"layoutFieldEntries")+" layout field references. Creation-form references="+profile["creationFormReferences"]+", operation references="+ModelCountText(profile,"creationOperationReferences")+", draft baseline entries="+ModelCountText(profile,"creationBaselineEntries")+". Observation is "+profile["status"]+" and took "+Convert.ToDouble(profile["captureMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms on the Workspace UI caller. Pending/created flags and discard approval do not certify worker completion, a saved file, UI application or physical release. "+GuiCacheDescription(profile);
        }
        static string GuiCacheDescription(Dictionary<string,object> profile){
            var caches=profile["guiCaches"] as Dictionary<string,object>;if(caches==null)return "GUI cache ownership detail is "+profile["guiCacheSnapshotStatus"]+".";
            return "Known GUI maps retain "+ModelCountText(caches,"launchEntries")+" launch-discovery entries, "+ModelCountText(caches,"dashboardCards")+" dashboard cards and command/config/Hytale window entries "+ModelCountText(caches,"commandWindows")+"/"+ModelCountText(caches,"configWindows")+"/"+ModelCountText(caches,"hytaleWindows")+". PZ cache maps hold index/catalog references, not measured image/item bytes. Cache observation is "+caches["status"]+" and took "+Convert.ToDouble(caches["captureMs"]).ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms; map removal does not confirm disposal or physical release.";
        }
        static string ModelCountText(Dictionary<string,object> models,string key){return models[key]==null?"unknown":Convert.ToString(models[key],System.Globalization.CultureInfo.InvariantCulture);}
        static void PublishUiRetention(long now) {
            if(!enabled)return; // Human Debug alone does not request REC work.
            long started=Stopwatch.GetTimestamp();DateTime startedUtc=DateTime.UtcNow;
            Dictionary<string,object> values=null,fontRelease=null,workspaceFacts=null;string status="available",reason="none",errorKind="none";
            try {
                // Read mutable registries only on their UI owner. Publish safe
                // scalar copies; never control/callback contents or raw exceptions.
                string sourceStatus;var sources=RetentionSources(uiSourceKeys,out sourceStatus);
                if(sourceStatus=="busy"){
                    status="partial";reason="shared_busy";
                    values=new Dictionary<string,object>{{"fontSnapshotStatus","busy"},{"workspaceSnapshotStatus","busy"},{"renderSnapshotStatus","busy"}};
                }else{
                    var operations=sources["EccOperations"] as IDictionary;
                    var lifetime=sources["GuiLifetime"] as IDictionary;
                    object fontOwner=sources["UiFontDiagnostics"];
                    var fonts=ObserveRetention("fonts",fontOwner);fontRelease=fonts.ReleaseHealth;
                    var registry=sources["UiRenderDiagnostics"] as IDictionary;var renders=RenderRetention(registry);
                    var workspace=ObserveWorkspaceRetention(lifetime);workspaceFacts=workspace.Counts;
                    values=new Dictionary<string,object>{
                        {"renderBatches",NumericField(renders,"batches")},{"renderRetainedEntries",NumericField(renders,"entries")},
                        {"renderRemainingEntries",NumericField(renders,"remaining")},{"renderCallbacks",NumericField(renders,"callbacks")},
                        {"fontRegistered",NumericField(fonts.Counts,"registeredFonts")},{"fontReferences",NumericField(fonts.Counts,"references")},
                        {"fontRetired",NumericField(fonts.Counts,"retiredFonts")},{"fontRetiredReferences",NumericField(fonts.Counts,"retiredReferences")},
                        {"fontSnapshotStatus",fonts.Status},{"fontSnapshotError",fonts.Error},
                        {"fontReleaseSnapshotStatus",fonts.ReleaseHealth==null?"unavailable":"available"},{"fontReleaseHealth",fonts.ReleaseHealth},
                        {"renderSnapshotStatus",registry==null?"absent":renders==null?"invalid":"available"},
                        {"workspace",workspace.Counts},{"workspaceSnapshotStatus",workspace.Status},{"workspaceSnapshotError",workspace.Error},
                        {"openForms",Application.OpenForms.Count},{"hookedControls",pauseProbe==null?null:(object)pauseProbe.Count},
                        {"guiRegisteredResources",MapCount(lifetime,"Resources")},{"popupScopes",MapCount(sources,"GuiPopupScopes")},
                        {"operationCallbacks",MapCount(operations,"Callbacks")},{"operationBatches",MapCount(operations,"Batches")},
                        {"operationReported",MapCount(operations,"Reported")},{"operationStages",MapCount(operations,"Stages")}
                    };
                    if(fonts.Status!="available" && fonts.Status!="absent"){status="partial";reason="font_"+fonts.Status;errorKind=fonts.Error;}
                    if(registry!=null && renders==null){status="partial";reason="render_invalid";errorKind="none";}
                    if(workspace.Status!="available" && workspace.Status!="absent"){status="partial";reason="workspace_"+workspace.Status;errorKind=workspace.Error;}
                    // Observation must not delay the UI behind recorder bookkeeping.
                    // A lost gate means unknown, not zero recent work or release.
                    bool entered=Monitor.TryEnter(uiWorkGate);
                    try{values["recentUiWork"]=entered?(object)recentUiWork.Count:null;values["uiWorkSnapshotStatus"]=entered?"available":"busy";}
                    finally{if(entered)Monitor.Exit(uiWorkGate);}
                    if(!entered){status="partial";reason="ui_work_busy";errorKind="none";}
                }
            }catch(Exception error){status="failed";reason="snapshot_failed";errorKind=SnapshotError(error.GetBaseException());values=new Dictionary<string,object>();}
            long ended=Stopwatch.GetTimestamp();DateTime endedUtc=DateTime.UtcNow;double elapsed=Math.Round(Ms(ended-started),3);
            values["snapshotStatus"]=status;values["snapshotError"]=errorKind;values["snapshotReason"]=reason;
            values["snapshotStartedAtUtc"]=startedUtc.ToString("o");values["snapshotEndedAtUtc"]=endedUtc.ToString("o");values["snapshotCaptureMs"]=elapsed;
            values["snapshotCallingManagedThreadId"]=Thread.CurrentThread.ManagedThreadId;
            // A failed receipt has fresh failure chronology and unknown counts;
            // it never relabels an older successful frame as newly measured.
            uiRetention=new UiRetentionFrame(ended,values);
            ObserveUiSnapshotHealth(status,reason,errorKind,startedUtc,endedUtc,started,ended,elapsed);
            // Publication stays outside collection timing and cannot relabel a
            // collected snapshot or cause a native release attempt to replay.
            try{ObserveWorkspaceRetentionHealth(workspaceFacts,now);}catch{}
            try{ObserveFontReleaseHealth(fontRelease);}catch(Exception error){Event("font_release_observer_error",new Dictionary<string,object>{{"errorType",SnapshotError(error.GetBaseException())}});}
        }
        static void ObserveUiSnapshotHealth(string status,string reason,string error,DateTime startedUtc,DateTime endedUtc,long started,long ended,double elapsed){
            bool limited=status!="available",recovered=!limited && uiSnapshotLimited,first=limited && !uiSnapshotLimited;
            if(limited){uiSnapshotLimitedPasses++;if(status=="failed")uiSnapshotFailedPasses++;uiSnapshotLastReason=reason;}
            if(first){uiSnapshotLimitedAt=started;uiSnapshotLimitedAtUtc=startedUtc;}
            bool due=uiSnapshotLastNotice==0 || Ms(ended-uiSnapshotLastNotice)>=30000;
            bool emit=first || recovered || (due && (limited || elapsed>=25));
            uiSnapshotLimited=limited;if(!emit)return;uiSnapshotLastNotice=ended;
            string transition=recovered?"recovered":first?"limited":limited?"summary":"slow";
            // Include the first collection in its episode; a later healthy slow
            // observation must not extend an already recovered failure.
            bool hasEpisode=(limited || recovered) && uiSnapshotLimitedAt!=0;
            double episode=hasEpisode?Math.Round(Ms(ended-uiSnapshotLimitedAt),3):0;
            if(reason!="shared_busy" && DebugLoggingEnabled)ActionLog(recovered?
                "ECC UI memory snapshot resumed reading its available owners without waiting. Missing optional owners remain absent; returned counts do not prove release or a leak. Collection took "+elapsed.ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms.":
                "ECC UI memory snapshot "+(limited?"could not read every owner without waiting":"took longer than its observation threshold")+" on the UI thread: "+SnapshotReason(reason)+". Unread counts stay unknown; ECC work continues. Collection took "+elapsed.ToString("0.###",System.Globalization.CultureInfo.InvariantCulture)+"ms.",false,true);
            Event("memory_ui_snapshot_health",new Dictionary<string,object>{{"transition",transition},{"status",status},{"reason",reason},{"errorType",error},{"lastLimitedReason",uiSnapshotLastReason},
                {"startedAtUtc",startedUtc.ToString("o")},{"endedAtUtc",endedUtc.ToString("o")},{"uiSnapshotCaptureMs",elapsed},{"limitedPasses",uiSnapshotLimitedPasses},{"failedPasses",uiSnapshotFailedPasses},
                {"episodeStartedAtUtc",hasEpisode?(object)uiSnapshotLimitedAtUtc.ToString("o"):null},{"episodeElapsedMs",episode},{"parentId",CurrentId}});
            if(status=="failed")Event("memory_ui_snapshot_error",new Dictionary<string,object>{{"errorType",error},{"reason",reason},{"uiSnapshotCaptureMs",elapsed}});
        }
        static string SnapshotReason(string reason){switch(reason){case "shared_busy":return "the shared owner registry is busy";case "workspace_failed":return "the Workspace query failed";case "workspace_ambiguous":return "multiple Workspace owners are registered";case "workspace_invalid":return "the Workspace returned invalid counts";case "workspace_wrong_thread":return "the Workspace requires its owning thread";case "workspace_unsupported":return "the Workspace has no supported passive snapshot";case "font_busy":return "font ownership is busy";case "font_failed":return "font ownership query failed";case "font_invalid":return "font ownership returned invalid counts";case "font_unsupported":return "the font owner does not expose a supported passive snapshot";case "render_invalid":return "render ownership counts are incomplete";case "ui_work_busy":return "recent UI-work bookkeeping is busy";case "snapshot_failed":return "collecting the UI ownership frame failed";default:return "the ownership observation returned";}}
        // Called only by the UI snapshot owner. Never inspect entry contents,
        // traverse control trees or keep callback/argument objects in the frame.
        static object RenderRetention(IDictionary registry) {
            if(registry==null)return null;
            try {
                long entries=0,remaining=0,callbacks=0;
                foreach(object value in registry.Values) {
                    var batch=value as IDictionary;if(batch==null)return null;
                    var retained=MapCount(batch,"Entries");var index=NumericField(batch,"Index");
                    if(!(retained is int)||!(index is int))return null;
                    if((int)retained<0||(int)index<0||(int)index>(int)retained)return null;
                    entries+=(int)retained;remaining+=Math.Max(0,(int)retained-(int)index);
                    foreach(string key in new[]{"Render","OnCompleted","Finish","TickHandler","DisposedHandler"})if(batch[key]!=null)callbacks++;
                }
                return new Dictionary<string,object>{{"batches",registry.Count},{"entries",entries},{"remaining",remaining},{"callbacks",callbacks}};
            }catch{return null;}
        }
        static object NumericField(object owner,string key) {
            try {
                var map=owner as IDictionary;
                object value=map==null?PSObject.AsPSObject(owner).Properties[key].Value:map[key];
                var wrapped=value as PSObject;if(wrapped!=null)value=wrapped.BaseObject;
                if(!(value is int || value is long || value is double || value is float))return null;
                double count=Convert.ToDouble(value,System.Globalization.CultureInfo.InvariantCulture);
                return count>=0 && !Double.IsInfinity(count) && count==Math.Truncate(count)?value:null;
            }catch{return null;}
        }
        static object GuiCount(Process process,uint kind) {
            try { uint value=GetGuiResources(process.Handle,kind);return value>0?(object)value:null; }catch{return null;}
        }
        static void RecordMemoryRetention(Process process,long now) {
            if(!enabled)return;
            long started=Stopwatch.GetTimestamp();DateTime captureStartedUtc=DateTime.UtcNow;
            try {
            var frame=uiRetention;
            IDictionary sources;string sourceStatus,sourceError="none";
            try{sources=RetentionSources(recorderSourceKeys,out sourceStatus);}
            catch(Exception error){sources=new Hashtable();sourceStatus="failed";sourceError=SnapshotError(error.GetBaseException());}
            var operations=sources["EccOperations"] as IDictionary;
            object history=sources["PerformanceHistory"],tail=sources["LogTailDiagnostics"],sensorRaw=sources["SensorOwnershipHealth"],counterRaw=sources["NativeCounterOwnershipHealth"];
            var sensors=SafeSensorOwnership(sensorRaw as IDictionary);
            var counterFrame=counterRaw as IDictionary;string counterStatus=counterRaw==null?"not_published":counterFrame==null?"invalid":counterFrame["status"] as string;
            var counters=counterFrame==null || counterStatus!="available"?null:SafeNativeCounterOwnership(counterFrame["facts"] as IDictionary);
            if(counterStatus=="available" && counters==null)counterStatus="invalid";
            if(counterStatus!="available"&&counterStatus!="invalid"&&counterStatus!="unsupported"&&counterStatus!="wrong_thread"&&counterStatus!="failed"&&counterStatus!="not_published")counterStatus="invalid";
            var historyCounts=ObserveRetention("history",history);
            RetentionObservation operationCounts;
            try{operationCounts=ObserveRetention("operations",operations==null?null:operations["Manager"]);}
            catch(Exception error){operationCounts=new RetentionObservation{Status="failed",Error=SnapshotError(error.GetBaseException())};}
            bool unavailable=sourceStatus=="busy" || sourceStatus=="failed";
            if(unavailable){
                historyCounts.Status=operationCounts.Status=counterStatus=sourceStatus;
                historyCounts.Error=operationCounts.Error=sourceError;
            }
            var values=new Dictionary<string,object>{
                {"sharedSnapshotStatus",sourceStatus},{"sharedSnapshotError",sourceError},
                {"nativeCounters",counters},{"nativeCounterSnapshotStatus",counterStatus},
                {"nativeCounterSnapshotAgeMs",counters==null?null:(object)Math.Max(0,Ms(Stopwatch.GetTimestamp()-Convert.ToInt64(counters["observedAtTicks"])))},
                {"hardwareSensors",sensors},{"hardwareSensorSnapshotStatus",unavailable?sourceStatus:sensorRaw==null?"not_published":sensors==null?"invalid":"available"},
                {"hardwareSensorSnapshotAgeMs",sensors==null?null:(object)Math.Max(0,Ms(Stopwatch.GetTimestamp()-Convert.ToInt64(sensors["observedAtTicks"])))},
                {"assemblies",AppDomain.CurrentDomain.GetAssemblies().Length},{"virtualBytes",process.VirtualMemorySize64},
                {"privateBytes",process.PrivateMemorySize64},{"workingSetBytes",process.WorkingSet64},
                {"managedHeapBytes",GC.GetTotalMemory(false)},{"gen2Collections",GC.CollectionCount(2)},
                {"gdiObjects",GuiCount(process,0)},{"userObjects",GuiCount(process,1)},
                {"ui",frame==null?null:frame.Values},{"uiSnapshotAgeMs",frame==null?null:(object)Math.Round(Ms(Stopwatch.GetTimestamp()-frame.At),3)},
                {"uiSnapshotStatus",frame==null?"not_published":frame.Values["snapshotStatus"]},{"uiSnapshotCaptureMs",frame==null?null:frame.Values["snapshotCaptureMs"]},
                {"uiSnapshotReason",frame==null?"not_published":frame.Values["snapshotReason"]},{"uiSnapshotError",frame==null?"none":frame.Values["snapshotError"]},
                {"history",historyCounts.Counts},{"historySnapshotStatus",historyCounts.Status},{"historySnapshotError",historyCounts.Error},
                {"historyRetentionHealth",historyCounts.RetentionHealth},{"historyRetentionSnapshotStatus",historyCounts.RetentionHealth==null?"unknown":"available"},
                {"operations",operationCounts.Counts},{"operationsSnapshotStatus",operationCounts.Status},{"operationsSnapshotError",operationCounts.Error},
                {"gameParserQueue",MapCount(sources,"GameParserQueue")},{"logTailReaders",NumericField(tail,"ReaderCount")},
                {"logTailCachedProfiles",NumericField(tail,"CachedProfiles")},{"logTailBufferedChars",NumericField(tail,"BufferedChars")},
                {"logTailBacklogBytes",NumericField(tail,"BacklogBytes")},{"logTailFaultedReaders",NumericField(tail,"FaultedReaders")},{"logTailFaultedSources",NumericField(tail,"FaultedSources")}
            };
            values["backgroundCaptureMs"]=values["captureMs"]=Math.Round(Ms(Stopwatch.GetTimestamp()-started),3);
            values["captureStartedAtUtc"]=captureStartedUtc.ToString("o");values["captureEndedAtUtc"]=DateTime.UtcNow.ToString("o");
            values["captureManagedThreadId"]=Thread.CurrentThread.ManagedThreadId;
            Event("memory_retention",values);
            ObserveHistoryRetention(historyCounts.RetentionHealth,now);
            }catch(Exception error){Event("memory_retention_error",new Dictionary<string,object>{{"errorType",SnapshotError(error.GetBaseException())},{"backgroundCaptureMs",Math.Round(Ms(Stopwatch.GetTimestamp()-started),3)}});}
        }

        static void ReportRecorderFailure(Exception error) {
            lock(queueGate){enabled=false;}
            failure="Diagnostic recorder failed: "+error.GetType().Name+". Final persistence and loss totals are unconfirmed.";
            RecorderNotice("REC stopped after a recorder error ("+error.GetType().Name+"). Final persistence and loss totals are unconfirmed. Other ECC logging is unchanged. Review recording status in Settings.",true);
        }

        static void RecordLoop(FileStream initialStream) {
            StreamWriter writer = null;
            Process process=null;
            try {
                recorderThread = GetCurrentThreadId();
                var json = new JavaScriptSerializer(); json.MaxJsonLength = 1048576;
                int segment = 1;
                process = Process.GetCurrentProcess();
                var threadTimes = new Dictionary<int, double>();
                double lastCpu = process.TotalProcessorTime.TotalMilliseconds;
                long lastAt = Stopwatch.GetTimestamp(), nextSample = lastAt,nextMemoryRetention=lastAt;
                long oldIdle = 0, oldKernel = 0, oldUser = 0; bool systemAvailable = GetSystemTimes(out oldIdle, out oldKernel, out oldUser);
                bool stalled = false;
                writer = new StreamWriter(initialStream, new System.Text.UTF8Encoding(false));
                long written=0;bool captureFull=false;
                string firstSampleUtc=null,lastSampleUtc=null;
                long sampleCount=0;
                int remainingQueue=0;
                var serialized=new System.Text.StringBuilder();
                while (!stopping || !queue.IsEmpty) {
                    Dictionary<string, object> entry;
                    int drained = 0;
                    while (drained++ < 256 && queue.TryDequeue(out entry)) {
                        if(drained==1) {
                            CheckCaptureDirectory(Path.GetDirectoryName(basePath));
                            CheckPortableFile(((FileStream)writer.BaseStream).SafeFileHandle);
                        }
                        serialized.Length=0;
                        try { json.Serialize(entry,serialized); }
                        catch(InvalidOperationException) {
                            // JavaScriptSerializer checks MaxJsonLength after appending.
                            if(serialized.Length<=json.MaxJsonLength)throw;
                            serialized=new System.Text.StringBuilder();
                            oversizedDrops++;Interlocked.Increment(ref dropped);continue;
                        }
                        string line=serialized.ToString();
                        if(serialized.Capacity>65536)serialized=new System.Text.StringBuilder();
                        int size=System.Text.Encoding.UTF8.GetByteCount(line)+System.Text.Encoding.UTF8.GetByteCount(Environment.NewLine);
                        if(size>maxBytes-1024){oversizedDrops++;Interlocked.Increment(ref dropped);continue;}
                        if(written+size>maxBytes-1024){
                            if(segment>=maxSegments){
                                lock(queueGate){
                                    enabled=false;
                                    remainingQueue=queue.Count;
                                    budgetDrops=1L+remainingQueue; // includes this dequeued row
                                    Interlocked.Add(ref dropped,budgetDrops);
                                }
                                failure="Diagnostic capture reached its configured size limit.";captureFull=true;
                                writer.WriteLine(json.Serialize(new Dictionary<string,object>{{"event","capture_limit"},{"atUtc",DateTime.UtcNow.ToString("o")},{"session",sessionId}}));
                                break;
                            }
                            writer.Flush();((FileStream)writer.BaseStream).Flush(true);
                            writer.Dispose();segment++;
                            writer=new StreamWriter(new FileStream(basePath+"-"+segment.ToString("000")+".jsonl",FileMode.CreateNew,FileAccess.Write,FileShare.ReadWrite),new System.Text.UTF8Encoding(false));
                            written=0;
                        }
                        writer.WriteLine(line);written+=size;Interlocked.Add(ref retainedBytes,size);
                        if(Object.Equals(entry["event"],"sample")){
                            lastSampleUtc=(string)entry["atUtc"];
                            if(sampleCount++==0)firstSampleUtc=lastSampleUtc;
                            sampleProgress=new SampleProgress {Count=sampleCount,First=firstSampleUtc,Last=lastSampleUtc};
                        }
                    }
                    writer.Flush();if(captureFull)break;
                    long now = Stopwatch.GetTimestamp();
                    double heartbeatAge = uiReady ? Ms(now - Interlocked.Read(ref heartbeat)) : 0;
                    if (uiReady && heartbeatAge >= 1000 && !stalled) { stalled = true; Event("ui_stall_detected", new Dictionary<string, object>{{"heartbeatAgeMs", Math.Round(heartbeatAge)}, {"uiThreadId", uiThread}, {"activeUiSpan", activeUiSpan}}); }
                    if (stalled && (!uiReady || heartbeatAge < 500)) { stalled = false; Event("ui_stall_recovered", null); }
                    if (!stopping && now >= nextSample) {
                        try {
                            long sampleStarted=Stopwatch.GetTimestamp();
                            process.Refresh(); double elapsed = Ms(now - lastAt), cpu = process.TotalProcessorTime.TotalMilliseconds;
                            var threads = new List<Dictionary<string, object>>();
                            var live = new HashSet<int>();
                            foreach (ProcessThread t in process.Threads) {
                                try {
                                    int id = t.Id; live.Add(id); double total = t.TotalProcessorTime.TotalMilliseconds, previous;
                                    string reason = null; try { if (t.ThreadState == System.Diagnostics.ThreadState.Wait) reason = t.WaitReason.ToString(); } catch { }
                                    if (threadTimes.TryGetValue(id, out previous)) threads.Add(new Dictionary<string, object> {
                                        {"id", id}, {"cpuMs", Math.Max(0, total - previous)}, {"oneCorePercent", Math.Round(Math.Max(0, total - previous) / Math.Max(1, elapsed) * 100, 2)},
                                        {"isUi", id == uiThread}, {"isRecorder", id == recorderThread}, {"state", t.ThreadState.ToString()}, {"waitReason", reason}
                                    });
                                    threadTimes[id] = total;
                                } catch { } finally { t.Dispose(); }
                            }
                            var obsolete = new List<int>(); foreach (int id in threadTimes.Keys) if (!live.Contains(id)) obsolete.Add(id);
                            foreach (int id in obsolete) threadTimes.Remove(id);
                            long idle, kernel, user; object systemCpu = null;
                            if (GetSystemTimes(out idle, out kernel, out user)) {
                                long total = (kernel - oldKernel) + (user - oldUser);
                                if (systemAvailable && total > 0) systemCpu = Math.Round(100.0 * (total - (idle - oldIdle)) / total, 2);
                                oldIdle = idle; oldKernel = kernel; oldUser = user; systemAvailable = true;
                            }
                            Event("sample", new Dictionary<string, object> {
                                {"intervalMs", Math.Round(elapsed)}, {"eccCpuMs", Math.Max(0, cpu - lastCpu)},
                                {"eccCpuPercent", Math.Round(Math.Max(0, cpu - lastCpu) / Math.Max(1, elapsed) / Environment.ProcessorCount * 100, 2)},
                                {"wholePcCpuPercent", systemCpu}, {"privateBytes", process.PrivateMemorySize64}, {"workingSetBytes", process.WorkingSet64},
                                {"handles", process.HandleCount}, {"managedHeapBytes", GC.GetTotalMemory(false)}, {"threads", threads}, {"threadCount", process.Threads.Count},
                                {"gen0Collections",GC.CollectionCount(0)},{"gen1Collections",GC.CollectionCount(1)},{"gen2Collections",GC.CollectionCount(2)},
                                {"uiHeartbeatAgeMs", Math.Round(heartbeatAge)}, {"maxUiGapMs", Interlocked.Exchange(ref maxGap, 0)}, {"activeUiSpan", activeUiSpan},
                                {"profiles", Count("Profiles")}, {"runningServers", Count("RunningServers")},
                                {"logQueue", Count("LogQueue")}, {"gameLogQueue", Count("GameLogQueue")}, {"discordOutbox", Count("DiscordOutbox")},
                                {"webhookQueue", Count("WebhookQueue")}, {"activeInstrumentedWorkers", activeWorkers},
                                {"diagnosticQueue", queue.Count}, {"droppedDiagnosticEvents", Interlocked.Read(ref dropped)}, {"recorderThreadId", recorderThread},
                                {"collectionMs",Math.Round(Ms(Stopwatch.GetTimestamp()-sampleStarted),3)}
                            });
                            if(now>=nextMemoryRetention){RecordMemoryRetention(process,now);nextMemoryRetention=now+15*Stopwatch.Frequency;}
                            lastCpu = cpu; lastAt = now;
                        } catch (Exception ex) { Event("sample_error", new Dictionary<string, object>{{"errorType", ex.GetType().Name}}); }
                        nextSample = now + (long)(interval * Stopwatch.Frequency / 1000.0);
                    }
                    if (!stopping) wake.WaitOne(200);
                }
                // Admission is closed. The last 1 KiB is reserved for the limit
                // marker and receipt, neither of which needs a queue slot.
                var stream=(FileStream)writer.BaseStream;
                CheckCaptureDirectory(Path.GetDirectoryName(basePath));
                CheckPortableFile(stream.SafeFileHandle);
                writer.Flush();stream.Flush(true);
                string receipt=json.Serialize(new Dictionary<string,object>{
                    {"event","session_terminal"},{"session",sessionId},{"atUtc",DateTime.UtcNow.ToString("o")},
                    {"segment",segment},{"outcome",captureFull?"capture_limit":"drained"},
                    {"sampleCount",sampleCount},{"firstSampleUtc",firstSampleUtc},{"lastSampleUtc",lastSampleUtc},
                    {"stopMarker",stopMarker},{"queueFullDrops",queueFullDrops},{"oversizedDrops",oversizedDrops},
                    {"budgetDrops",budgetDrops},{"remainingQueue",remainingQueue},{"droppedDiagnosticEvents",Interlocked.Read(ref dropped)}
                });
                if(stream.Length+System.Text.Encoding.UTF8.GetByteCount(receipt+Environment.NewLine)>maxBytes)
                    throw new IOException("Insufficient terminal receipt space.");
                writer.WriteLine(receipt);writer.Flush();stream.Flush(true);
                Interlocked.Add(ref retainedBytes,stream.Length-written);
                // A failed terminal flush must take the writer-error path instead.
                if(captureFull){
                    // The Program Log does not wrap. Keep the stop reason and recovery action first.
                    string coverage=sampleCount==0?"No samples.":sampleCount==1?"One sample at "+lastSampleUtc+".":sampleCount+" samples (gaps possible): "+firstSampleUtc+" to "+lastSampleUtc+".";
                    RecorderNotice("REC stopped: configured "+((long)maxBytes*maxSegments/1048576)+" MiB limit. Budget drops: "+budgetDrops+". Archive Logs/Diagnostics elsewhere. "+coverage,false);
                }
            } catch (Exception ex) { ReportRecorderFailure(ex); }
            finally {
                // Do not let a second Flush failure escape a background thread
                // or replace the original failure. Release abandoned payloads.
                Exception cleanup=null;
                try { if(writer!=null)writer.Dispose();else initialStream.Dispose(); }
                catch(Exception ex){cleanup=ex;}
                try { if(process!=null)process.Dispose(); }catch(Exception ex){if(cleanup==null)cleanup=ex;}
                var lease=storageLease;storageLease=null;
                try { if(lease!=null)lease.Dispose(); }catch(Exception ex){if(cleanup==null)cleanup=ex;}
                enabled=false;
                Dictionary<string,object> abandoned;
                while(queue.TryDequeue(out abandoned)) { }
                if(cleanup!=null){
                    if(failure==null)ReportRecorderFailure(cleanup);
                    else RecorderNotice("REC cleanup also failed ("+cleanup.GetType().Name+").",true);
                }
            }
        }

        public static bool IsStopped { get { return recorder==null || !recorder.IsAlive; } }
        public static void RequestStop() {
            // Same gate as Event. Never wait for file I/O, export or Join on a UI request.
            lock(queueGate){
                if(recorder==null || stopping || !enabled)return;
                long before=queueFullDrops;
                Event("session_end",new Dictionary<string,object>{{"droppedDiagnosticEvents",Interlocked.Read(ref dropped)}});
                stopMarker=queueFullDrops==before?"queued":"queue_full";
                enabled=false;stopping=true;wake.Set();
            }
        }
        public static void Stop() {
            Thread target;
            lock(lifecycle){RequestStop();target=recorder;}
            if(target!=null && Thread.CurrentThread!=target)target.Join();
        }
        public static void StopUiPulse(){if(pauseProbe!=null){pauseProbe.Dispose();pauseProbe=null;}if(attachedForm!=null){attachedForm.Shown-=shownHandler;attachedForm.FormClosed-=closedHandler;attachedForm=null;}if(pulse!=null){pulse.Stop();pulse.Dispose();pulse=null;}uiReady=false;uiRetention=null;nextUiRetention=0;uiSnapshotLimited=false;uiSnapshotLastNotice=uiSnapshotLimitedAt=uiSnapshotLimitedPasses=uiSnapshotFailedPasses=0;uiSnapshotLastReason="none";workspaceRetentionOwner=null;workspaceRetentionBlocked=false;workspaceRetentionLastNotice=workspaceRetentionFailuresSeen=0;fontReleaseSeen=fontReleaseBlocked=false;fontReleaseFailuresSeen=fontReleaseRecoveriesSeen=fontReleaseLastNotice=0;pulseCpuAt=0;pulseCpuAvailable=false;}
    }
}
