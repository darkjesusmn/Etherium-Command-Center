using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    // Scalar rollback observations only. Returned release calls are not a
    // claim of kernel resource release; the original exception stays separate.
    [Serializable] public sealed class PriorityLaunchRollback {
        public string Id { get; internal set; }
        public string OwnerId { get; internal set; }
        public string JobStop { get; internal set; }
        public string ProcessStop { get; internal set; }
        public string Wait { get; internal set; }
        public string Release { get; internal set; }
        public string SetupRelease { get; internal set; }
        public bool ProcessCreated { get; internal set; }
        public bool ExitObserved { get; internal set; }
        public DateTime? ExitObservedUtc { get; internal set; }
        public bool OwnerRetained { get; internal set; }
        public int CleanupFailures { get; internal set; }
        public double ElapsedMs { get; internal set; }
        public DateTime ObservedUtc { get; internal set; }
    }
    [Serializable] public sealed class PriorityLaunchFailureException : Exception {
        readonly PriorityLaunchRollback receipt;
        [NonSerialized] readonly PriorityLaunchJob owner;
        public PriorityLaunchRollback Rollback { get { return receipt; } }
        // A method avoids exposing live handles as serializable exception
        // properties. Only the same-process coordinator requests this owner.
        public PriorityLaunchJob GetRetainedOwner() { return owner; }
        internal PriorityLaunchFailureException(Exception original,PriorityLaunchJob retained,PriorityLaunchRollback observation)
            :base("Suspended launch failed; original cause and rollback outcome are separate.",original){owner=retained;receipt=observation;}
        PriorityLaunchFailureException(System.Runtime.Serialization.SerializationInfo info,System.Runtime.Serialization.StreamingContext context):base(info,context){receipt=(PriorityLaunchRollback)info.GetValue("LaunchRollback",typeof(PriorityLaunchRollback));}
        public override void GetObjectData(System.Runtime.Serialization.SerializationInfo info,System.Runtime.Serialization.StreamingContext context){base.GetObjectData(info,context);info.AddValue("LaunchRollback",receipt,typeof(PriorityLaunchRollback));}
    }
    public sealed class PriorityJobIdentity {
        public int Pid { get; internal set; }
        public long StartedUtc { get; internal set; }
    }

    // Immutable, payload-free first-fault receipt. Publication never takes the
    // writer lock: a blocked flush must not also block the monitor's health read.
    public sealed class PriorityCaptureFault {
        public string Stream { get; internal set; }
        public string Phase { get; internal set; }
        public string FailureKind { get; internal set; }
        public DateTime DetectedUtc { get; internal set; }
        public DateTime CaptureStartedUtc { get; internal set; }
        public double CaptureElapsedMs { get; internal set; }
        public int ReaderThreadId { get; internal set; }
        public bool DrainOnly { get; internal set; }
        internal long DetectedTimestamp;
        public double ElapsedSinceDetectionMs() {
            return Math.Max(0,(Stopwatch.GetTimestamp()-DetectedTimestamp)*1000.0/Stopwatch.Frequency);
        }
    }

    // Used by priority-enabled server/Fika launches. No scheduling limits or kill-on-close.
    // Optional owned output readers drain pipes; no process watcher is created.
    // A suspended launch is assigned before execution, closing the fast-wrapper ownership race.
    public sealed class PriorityLaunchJob : IDisposable {
        readonly object gate = new object();
        SafeFileHandle job;
        SafeFileHandle thread;
        // A failed assignment can leave the child outside the job. Keep the
        // exact creation handle; PID/name lookup must never authorize rollback.
        SafeFileHandle failedProcess;
        readonly List<SafeFileHandle> setupHandles=new List<SafeFileHandle>();
        IntPtr setupAttributes,setupHandleBuffer;
        bool setupAttributesInitialized;
        bool nativeProcessCreated;
        int setupCleanupFailures;
        PriorityLaunchRollback rollback;
        public PriorityLaunchRollback LastRollback { get { lock(gate) { return rollback; } } }
        bool resumed;
        readonly object outputGate = new object();
        StreamReader standardOutput,standardError;
        StreamWriter captureWriter;
        Action<string,string> portableGuard;
        string applicationRoot,capturePath;
        long checkedAt;
        int remaining;
        Thread outputReader,errorReader;
        string captureFailure;
        PriorityCaptureFault captureFault;
        // Counts only bytes actually consumed from a pipe after its fault.
        // Bytes inside a decoder or an uncertain write cannot be inferred.
        long stdoutDiscarded,stderrDiscarded;
        int drainFailures;
        public int CaptureDrainFailures { get { return Thread.VolatileRead(ref drainFailures); } }
        public long StdoutDiscardedBytes { get { return Interlocked.Read(ref stdoutDiscarded); } }
        public long StderrDiscardedBytes { get { return Interlocked.Read(ref stderrDiscarded); } }
        long captureStartedTimestamp;
        DateTime captureStartedUtc;
        public string CaptureFailure { get { return captureFailure ?? ""; } }
        public PriorityCaptureFault CaptureFault { get { return Interlocked.CompareExchange(ref captureFault,null,null); } }
        public bool CaptureReadersRunning { get { return (outputReader!=null && outputReader.IsAlive) || (errorReader!=null && errorReader.IsAlive); } }
        public Process RootProcess { get; private set; }
        public int CreatedProcessId { get; private set; }
        public StreamWriter StandardInput { get; private set; }
        public string Generation { get; private set; }
        public long RootStartedUtc { get; private set; }
        public bool IsDisposed { get { lock(gate) { return job==null && failedProcess==null && setupHandles.Count==0 && setupAttributes==IntPtr.Zero && setupHandleBuffer==IntPtr.Zero; } } }
        public bool IsResumed { get { lock(gate) { return resumed; } } }

        [StructLayout(LayoutKind.Sequential)] struct Security {
            public int Length; public IntPtr Descriptor; public int Inherit;
        }
        [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)] struct Startup {
            public int Size; public string Reserved; public string Desktop; public string Title;
            public int X,Y,Width,Height,XChars,YChars,Fill,Flags; public short Show,ReservedSize;
            public IntPtr ReservedData,Input,Output,Error;
        }
        [StructLayout(LayoutKind.Sequential)] struct StartupEx { public Startup Info; public IntPtr Attributes; }
        [StructLayout(LayoutKind.Sequential)] struct ProcessInfo { public IntPtr Process,Thread; public int Pid,Tid; }
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern SafeFileHandle CreateJobObject(IntPtr attributes,string name);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool AssignProcessToJobObject(SafeFileHandle job,SafeFileHandle process);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool QueryInformationJobObject(SafeFileHandle job,int type,IntPtr data,int length,out int returned);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool IsProcessInJob(SafeFileHandle process,SafeFileHandle job,out bool member);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool TerminateJobObject(SafeFileHandle job,uint code);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool TerminateProcess(SafeFileHandle process,uint code);
        [DllImport("kernel32.dll", SetLastError=true)] static extern uint ResumeThread(SafeFileHandle thread);
        [DllImport("kernel32.dll", SetLastError=true)] static extern SafeFileHandle OpenProcess(uint access,bool inherit,int pid);
        [DllImport("kernel32.dll", SetLastError=true)] static extern uint WaitForSingleObject(SafeFileHandle handle,uint timeout);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool GetProcessTimes(SafeFileHandle process,out long creation,out long exit,out long kernel,out long user);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool CreatePipe(out IntPtr read,out IntPtr write,ref Security attributes,int size);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool SetHandleInformation(SafeFileHandle handle,uint mask,uint flags);
        [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int kind);
        [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool DuplicateHandle(IntPtr sourceProcess,IntPtr source,IntPtr targetProcess,out SafeFileHandle target,uint access,bool inherit,uint options);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern SafeFileHandle CreateFile(string name,uint access,uint share,ref Security attributes,uint disposition,uint flags,IntPtr template);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool InitializeProcThreadAttributeList(IntPtr list,int count,int flags,ref IntPtr size);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool UpdateProcThreadAttribute(IntPtr list,uint flags,IntPtr attribute,IntPtr value,IntPtr size,IntPtr previous,IntPtr returned);
        [DllImport("kernel32.dll")] static extern void DeleteProcThreadAttributeList(IntPtr list);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern bool CreateProcess(string application,StringBuilder command,IntPtr processAttributes,IntPtr threadAttributes,bool inherit,uint flags,IntPtr environment,string directory,ref StartupEx startup,out ProcessInfo process);

        static void Check(bool ok,string action) { if(!ok) throw new Win32Exception(Marshal.GetLastWin32Error(),action); }
        static long Birth(SafeFileHandle process) {
            long creation,exit,kernel,user;
            Check(GetProcessTimes(process,out creation,out exit,out kernel,out user),"Read owned process creation identity");
            long ticks=DateTime.FromFileTimeUtc(creation).Ticks;
            return ticks-ticks%10;
        }
        static SafeFileHandle NullHandle(uint access,ref Security security) {
            var handle=CreateFile("NUL",access,3,ref security,3,0,IntPtr.Zero);
            if(handle.IsInvalid) {handle.Dispose();throw new Win32Exception(Marshal.GetLastWin32Error(),"Open child null stream");}
            return handle;
        }

        // ECC stages its own temporary files under Requirements\Temp. Native games
        // must see the original user temp paths, without changing the host process.
        private static string OriginalTemp(string name) {
            string current=Environment.GetEnvironmentVariable(name);
            if(String.IsNullOrEmpty(current) || !current.TrimEnd('\\','/').Replace('/','\\').EndsWith("\\Requirements\\Temp",StringComparison.OrdinalIgnoreCase))return null;
            string original=Environment.GetEnvironmentVariable("ECC_ORIGINAL_"+name);
            return String.IsNullOrWhiteSpace(original)?null:original;
        }
        public static bool HasPortableTemp {
            get {return OriginalTemp("TEMP")!=null || OriginalTemp("TMP")!=null;}
        }
        public static void PrepareGameEnvironment(ProcessStartInfo info) {
            if(!HasPortableTemp || info.UseShellExecute)return;
            foreach(string name in new[]{"TEMP","TMP"}){
                string original=OriginalTemp(name);
                if(original!=null)info.EnvironmentVariables[name]=original;
                info.EnvironmentVariables.Remove("ECC_ORIGINAL_"+name);
            }
        }
        private static IntPtr GameEnvironment() {
            if(!HasPortableTemp)return IntPtr.Zero;
            var variables=new SortedDictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach(System.Collections.DictionaryEntry pair in Environment.GetEnvironmentVariables())
                variables[(string)pair.Key]=(string)pair.Value;
            foreach(string name in new[]{"TEMP","TMP"}){
                string original=OriginalTemp(name);
                if(original!=null)variables[name]=original;
                variables.Remove("ECC_ORIGINAL_"+name);
            }
            var block=new StringBuilder();
            foreach(var pair in variables)block.Append(pair.Key).Append('=').Append(pair.Value).Append('\0');
            // StringToHGlobalUni appends the second terminating NUL.
            return Marshal.StringToHGlobalUni(block.ToString());
        }
        public static PriorityLaunchJob StartSuspended(string executable,string arguments,string directory,bool redirectInput,bool hideWindow) {
            return StartSuspended(executable,arguments,directory,redirectInput,hideWindow,false,null);
        }
        public static PriorityLaunchJob StartSuspended(string executable,string arguments,string directory,bool redirectInput,bool hideWindow,bool redirectOutput,Encoding outputEncoding) {
            return StartSuspended(executable,arguments,directory,redirectInput,hideWindow,redirectOutput,outputEncoding,null,null);
        }
        public static PriorityLaunchJob StartSuspended(string executable,string arguments,string directory,bool redirectInput,bool hideWindow,bool redirectOutput,Encoding outputEncoding,Encoding inputEncoding,Encoding errorEncoding) {
            return StartSuspended(executable,arguments,directory,redirectInput,hideWindow,redirectOutput,outputEncoding,inputEncoding,errorEncoding,false,1);
        }
        static SafeFileHandle CopyStandard(int kind) {
            IntPtr source=GetStdHandle(kind);
            if(source==IntPtr.Zero || source==new IntPtr(-1))return null;
            SafeFileHandle copy;
            if(!DuplicateHandle(GetCurrentProcess(),source,GetCurrentProcess(),out copy,0,true,2)) {
                if(copy!=null)copy.Dispose();
                throw new Win32Exception(Marshal.GetLastWin32Error(),"Preserve child console stream");
            }
            return copy;
        }
        // Also compiled alone by Add-Type. The desktop worker owns the optional numeric collector.
        private static void RecordWorkerSpan(string name, long since, bool failed) {
            try {
                var work=AppDomain.CurrentDomain.GetData("Ecc.WorkerTiming") as System.Collections.Hashtable;
                if(work==null)return;
                double ms=(System.Diagnostics.Stopwatch.GetTimestamp()-since)*1000.0/System.Diagnostics.Stopwatch.Frequency;
                lock(work.SyncRoot) {
                    var row=work[name] as System.Collections.Hashtable;
                    if(row==null)work[name]=row=new System.Collections.Hashtable();
                    row["calls"]=Convert.ToInt32(row["calls"])+1;
                    row["errors"]=Convert.ToInt32(row["errors"])+(failed?1:0);
                    row["ms"]=Convert.ToDouble(row["ms"])+ms;
                }
            } catch(Exception) { /* Timing must never affect the caller. */ }
        }
        public static PriorityLaunchJob StartSuspended(string executable,string arguments,string directory,bool redirectInput,bool hideWindow,bool redirectOutput,Encoding outputEncoding,Encoding inputEncoding,Encoding errorEncoding,bool preserveConsole,int windowStyle) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=StartSuspendedMeasured(executable, arguments, directory, redirectInput, hideWindow, redirectOutput, outputEncoding, inputEncoding, errorEncoding, preserveConsole, windowStyle);
                failed=false;
                return value;
            } finally { RecordWorkerSpan("PriorityLaunchJob.StartSuspended",since,failed); }
        }
        private static PriorityLaunchJob StartSuspendedMeasured(string executable,string arguments,string directory,bool redirectInput,bool hideWindow,bool redirectOutput,Encoding outputEncoding,Encoding inputEncoding,Encoding errorEncoding,bool preserveConsole,int windowStyle) {
            if(!Path.IsPathRooted(executable) || !File.Exists(executable)) throw new ArgumentException("An existing absolute executable path is required.");
            if(executable.IndexOf('"')>=0 || !Directory.Exists(directory)) throw new ArgumentException("Invalid executable or working directory.");
            var owner=new PriorityLaunchJob();owner.Generation=Guid.NewGuid().ToString("N");
            SafeFileHandle childInput=null,childOutput=null,childError=null,parentInput=null,parentOutput=null,parentError=null,processHandle=null;
            IntPtr attributes=IntPtr.Zero,handles=IntPtr.Zero;
            bool initialized=false;
            Exception launchFailure=null;
            try {
                owner.job=CreateJobObject(IntPtr.Zero,null);
                if(owner.job.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(),"Create launch ownership job");
                var security=new Security {Length=Marshal.SizeOf(typeof(Security)),Inherit=1};
                if(redirectInput) {
                    IntPtr read,write;Check(CreatePipe(out read,out write,ref security,0),"Create child input pipe");
                    childInput=new SafeFileHandle(read,true);parentInput=new SafeFileHandle(write,true);
                    Check(SetHandleInformation(parentInput,1,0),"Exclude parent input handle from child inheritance");
                } else childInput=preserveConsole&&!hideWindow?CopyStandard(-10):NullHandle(0x80000000,ref security);
                if(redirectOutput) {
                    IntPtr read,write;Check(CreatePipe(out read,out write,ref security,0),"Create child output pipe");
                    parentOutput=new SafeFileHandle(read,true);childOutput=new SafeFileHandle(write,true);
                    Check(SetHandleInformation(parentOutput,1,0),"Exclude parent output handle from child inheritance");
                    Check(CreatePipe(out read,out write,ref security,0),"Create child error pipe");
                    parentError=new SafeFileHandle(read,true);childError=new SafeFileHandle(write,true);
                    Check(SetHandleInformation(parentError,1,0),"Exclude parent error handle from child inheritance");
                }else if(preserveConsole&&!hideWindow) {childOutput=CopyStandard(-11);childError=CopyStandard(-12);}
                else childOutput=NullHandle(0x40000000,ref security);
                var startup=new StartupEx();startup.Info.Size=Marshal.SizeOf(typeof(StartupEx));
                startup.Info.Flags=0x101;startup.Info.Input=childInput!=null?childInput.DangerousGetHandle():IntPtr.Zero;
                startup.Info.Output=childOutput!=null?childOutput.DangerousGetHandle():IntPtr.Zero;startup.Info.Error=childError!=null?childError.DangerousGetHandle():startup.Info.Output;
                startup.Info.Show=(short)(hideWindow?0:windowStyle);
                IntPtr size=IntPtr.Zero;InitializeProcThreadAttributeList(IntPtr.Zero,1,0,ref size);
                attributes=Marshal.AllocHGlobal(size);Check(InitializeProcThreadAttributeList(attributes,1,0,ref size),"Initialize launch handle list");initialized=true;
                var inherited=new System.Collections.Generic.List<IntPtr>();
                foreach(var value in new[]{startup.Info.Input,startup.Info.Output,startup.Info.Error})if(value!=IntPtr.Zero && !inherited.Contains(value))inherited.Add(value);
                int handleCount=inherited.Count;
                handles=Marshal.AllocHGlobal(IntPtr.Size*handleCount);
                for(int i=0;i<handleCount;i++)Marshal.WriteIntPtr(handles,IntPtr.Size*i,inherited[i]);
                if(handleCount!=0)Check(UpdateProcThreadAttribute(attributes,0,new IntPtr(0x20002),handles,new IntPtr(IntPtr.Size*handleCount),IntPtr.Zero,IntPtr.Zero),"Restrict child inherited handles");
                startup.Attributes=handleCount!=0?attributes:IntPtr.Zero;
                ProcessInfo created;
                uint flags=0x00000004|0x00080000; // CREATE_SUSPENDED | EXTENDED_STARTUPINFO_PRESENT
                if(hideWindow) flags|=0x08000000; // CREATE_NO_WINDOW
                else if(preserveConsole && !redirectOutput && startup.Info.Output==IntPtr.Zero)flags|=0x00000010; // CREATE_NEW_CONSOLE initializes missing standard handles
                IntPtr environment=GameEnvironment();
                try {
                    if(environment!=IntPtr.Zero)flags|=0x400; // CREATE_UNICODE_ENVIRONMENT
                    Check(CreateProcess(executable,new StringBuilder("\""+executable+"\" "+(arguments??"")),IntPtr.Zero,IntPtr.Zero,handleCount!=0,flags,environment,directory,ref startup,out created),"Create suspended owned launcher");
                } finally {if(environment!=IntPtr.Zero)Marshal.FreeHGlobal(environment);}
                owner.nativeProcessCreated=true;
                owner.CreatedProcessId=created.Pid;
                processHandle=new SafeFileHandle(created.Process,true);owner.thread=new SafeFileHandle(created.Thread,true);
                owner.RootStartedUtc=Birth(processHandle);
                Check(AssignProcessToJobObject(owner.job,processHandle),"Assign suspended launcher to ownership job");
                owner.RootProcess=Process.GetProcessById(created.Pid); // retained before execution
                var retained=owner.RootProcess.Handle;
                if(parentInput!=null) {
                    var stream=new FileStream(parentInput,FileAccess.Write);
                    parentInput=null;owner.StandardInput=new StreamWriter(stream,inputEncoding??Console.InputEncoding);owner.StandardInput.AutoFlush=true;
                }
                if(parentOutput!=null) {
                    var stream=new FileStream(parentOutput,FileAccess.Read);parentOutput=null;
                    owner.standardOutput=new StreamReader(stream,outputEncoding??Console.OutputEncoding,true,4096);
                    stream=new FileStream(parentError,FileAccess.Read);parentError=null;
                    owner.standardError=new StreamReader(stream,errorEncoding??outputEncoding??Console.OutputEncoding,true,4096);
                }
                return owner;
            } catch(Exception error) {
                launchFailure=error;
                owner.failedProcess=processHandle;processHandle=null;
                // Consume termination and wait results. Failure/timeout keeps
                // the exact owner reachable through the original exception.
                owner.RollbackFailedLaunch();throw;
            } finally {
                owner.setupAttributes=attributes;owner.setupAttributesInitialized=initialized;owner.setupHandleBuffer=handles;
                foreach(var handle in new[]{childInput,childOutput,childError,parentInput,parentOutput,parentError})if(handle!=null)owner.setupHandles.Add(handle);
                Exception cleanup=owner.ReleaseSetupResources();
                if(cleanup==null && processHandle!=null){
                    try{processHandle.Dispose();processHandle=null;}catch(Exception error){cleanup=error;owner.setupCleanupFailures++;}
                }
                if(cleanup!=null && launchFailure==null){
                    launchFailure=cleanup;owner.failedProcess=processHandle;processHandle=null;
                    owner.RollbackFailedLaunch();
                }
                if(launchFailure!=null)throw owner.FinishRollbackReceipt(launchFailure);
            }
        }
        Exception ReleaseSetupResources() {
            Exception first=null;
            if(setupAttributesInitialized){try{DeleteProcThreadAttributeList(setupAttributes);setupAttributesInitialized=false;}catch(Exception error){first=error;setupCleanupFailures++;}}
            if(!setupAttributesInitialized && setupAttributes!=IntPtr.Zero){try{Marshal.FreeHGlobal(setupAttributes);setupAttributes=IntPtr.Zero;}catch(Exception error){if(first==null)first=error;setupCleanupFailures++;}}
            if(setupHandleBuffer!=IntPtr.Zero){try{Marshal.FreeHGlobal(setupHandleBuffer);setupHandleBuffer=IntPtr.Zero;}catch(Exception error){if(first==null)first=error;setupCleanupFailures++;}}
            for(int i=setupHandles.Count-1;i>=0;i--){try{setupHandles[i].Dispose();setupHandles.RemoveAt(i);}catch(Exception error){if(first==null)first=error;setupCleanupFailures++;}}
            return first;
        }
        PriorityLaunchFailureException FinishRollbackReceipt(Exception original) {
            rollback.OwnerRetained=!IsDisposed;rollback.CleanupFailures=setupCleanupFailures;rollback.ObservedUtc=DateTime.UtcNow;
            rollback.SetupRelease=setupHandles.Count==0&&setupAttributes==IntPtr.Zero&&setupHandleBuffer==IntPtr.Zero?"returned":"failed";
            // Typed internal handoff, never Exception.Data or diagnostic
            // payload. Exception.Data may reject nonserializable handles and
            // would replace the original failure. Only safe receipt data may
            // cross serialization; exact live ownership stays in this process.
            return new PriorityLaunchFailureException(original,rollback.OwnerRetained?this:null,rollback);
        }
        public PriorityLaunchRollback RollbackFailedLaunch() {
            lock(gate){
                if(resumed)throw new InvalidOperationException("A resumed launch must use its registered native ownership path.");
                var clock=Stopwatch.StartNew();var row=new PriorityLaunchRollback {Id=Guid.NewGuid().ToString("N"),OwnerId=Generation,JobStop="not_attempted",ProcessStop="not_attempted",Wait="not_created",Release="not_attempted",SetupRelease="not_attempted",ObservedUtc=DateTime.UtcNow};
                bool hasRaw=failedProcess!=null&&!failedProcess.IsInvalid;
                row.ProcessCreated=nativeProcessCreated||hasRaw||RootProcess!=null;
                if(row.ProcessCreated)row.Wait="unavailable";
                // A previous signaled wait remains evidence of this exact
                // owner's exit after its process handle closed. Retrying only
                // retained setup cleanup must not invent a new wait or age.
                if(!hasRaw && RootProcess==null && rollback!=null && rollback.ExitObserved){row.Wait="previously_signaled";row.ExitObservedUtc=rollback.ExitObservedUtc;}
                if(job!=null&&!job.IsInvalid){try{row.JobStop=TerminateJobObject(job,1)?"returned_true":"returned_false";}catch{row.JobStop="threw";}}
                if(hasRaw){
                    try{row.ProcessStop=TerminateProcess(failedProcess,1)?"returned_true":"returned_false";}catch{row.ProcessStop="threw";}
                    try{uint wait=WaitForSingleObject(failedProcess,5000);row.Wait=wait==0?"signaled":wait==258?"timeout":wait==UInt32.MaxValue?"failed":"unexpected";}catch{row.Wait="threw";}
                }else if(RootProcess!=null){try{row.Wait=RootProcess.WaitForExit(5000)?"signaled":"timeout";}catch{row.Wait="threw";}}
                row.ExitObserved=row.Wait=="signaled"||row.Wait=="previously_signaled";
                if(row.Wait=="signaled")row.ExitObservedUtc=DateTime.UtcNow;
                if(!row.ProcessCreated||row.ExitObserved){
                    try{
                        // Once assigned, an empty owned job is still required;
                        // a root exit alone cannot release a remaining tree.
                        if(job!=null&&!job.IsInvalid && Snapshot().Length!=0)throw new InvalidOperationException("Owned launch members remain; failed launch owner retained.");
                        Release();row.Release="returned";
                    }catch{row.Release="failed";setupCleanupFailures++;}
                }
                row.SetupRelease=setupHandles.Count==0&&setupAttributes==IntPtr.Zero&&setupHandleBuffer==IntPtr.Zero?"returned":"failed";
                row.OwnerRetained=!IsDisposed;row.CleanupFailures=setupCleanupFailures;row.ElapsedMs=clock.Elapsed.TotalMilliseconds;row.ObservedUtc=DateTime.UtcNow;rollback=row;return row;
            }
        }
        void RecordCaptureFault(Exception error,string stream,string phase,bool drainOnly) {
            // Preserve the compatibility cause privately. Human/REC consumers
            // use only the safe snapshot, never exception text or pipe contents.
            long detected=Stopwatch.GetTimestamp();
            var fault=new PriorityCaptureFault {
                Stream=stream,Phase=phase,DrainOnly=drainOnly,
                FailureKind=error is DecoderFallbackException?"decode":error is UnauthorizedAccessException?"access_denied":error is IOException?"io":error is ObjectDisposedException?"disposed":"other",
                DetectedUtc=DateTime.UtcNow,DetectedTimestamp=detected,
                CaptureStartedUtc=captureStartedUtc,
                CaptureElapsedMs=Math.Max(0,(detected-captureStartedTimestamp)*1000.0/Stopwatch.Frequency),
                ReaderThreadId=Thread.CurrentThread.ManagedThreadId
            };
            // One terminal fault per capture; another healthy stream or EOF is
            // not recovery. There is no new retry, callback, or per-chunk event.
            if(Interlocked.CompareExchange(ref captureFault,fault,null)==null) {
                string message;
                try { message=error.Message; } catch { message=fault.FailureKind; }
                Interlocked.CompareExchange(ref captureFailure,message,null);
            }
        }
        void DrainOutput(StreamReader reader,string stream) {
            string phase="read";
            try {
                var buffer=new char[4096];int carry=0;
                while(true) {
                    phase="read";
                    int received=reader.Read(buffer,carry,buffer.Length-carry);
                    int count=received+carry;
                    if(count==0)break;
                    // Flush completes the shared UTF-8 encoder. Keep a split
                    // surrogate pair on this reader across chunks so neither
                    // Flush nor the other stream can separate its halves.
                    carry=received>0 && Char.IsHighSurrogate(buffer[count-1])?1:0;
                    count-=carry;
                    if(count>0) {
                        lock(outputGate) {
                            phase="write";
                            // A saved profile may claim the capture directory
                            // after launch. Check on first output and periodically
                            // thereafter, using the managed capture budget.
                            if(portableGuard!=null) {
                                if(remaining==0 || Stopwatch.GetTimestamp()-checkedAt>=Stopwatch.Frequency/4) {
                                    portableGuard(applicationRoot,capturePath);
                                    checkedAt=Stopwatch.GetTimestamp();remaining=32;
                                }
                                remaining--;
                            }
                            captureWriter.Write(buffer,0,count);
                            phase="flush";captureWriter.Flush();
                        }
                    }
                    if(carry!=0)buffer[0]=buffer[count];
                    if(received==0)break;
                }
            } catch(Exception error) {
                // A decoder or file failure does not break the pipe. Leaving
                // it open without a consumer can block the running child.
                // A failed pipe read itself is terminal and must not spin.
                bool drainOnly=phase!="read" || error is DecoderFallbackException;
                RecordCaptureFault(error,stream,phase,drainOnly);
                if(!drainOnly)return;
                try {
                    var discard=new byte[4096];int count;
                    while((count=reader.BaseStream.Read(discard,0,discard.Length))>0) {
                        if(stream=="stdout")Interlocked.Add(ref stdoutDiscarded,count);
                        else Interlocked.Add(ref stderrDiscarded,count);
                    }
                } catch(Exception) {
                    // A later drain failure cannot replace the original fault.
                    Interlocked.Increment(ref drainFailures);
                }
            }
        }
        // This helper also compiles independently of the diagnostics module.
        public void BindPortableGuard(string root,Type diagnostics) {
            if(diagnostics==null)throw new InvalidOperationException("Capture storage policy unavailable.");
            var method=diagnostics.GetMethod("AssertPortableWrite",new[]{typeof(string),typeof(string)});
            lock(gate) {
                if(resumed || captureWriter!=null)throw new InvalidOperationException("Capture guard must be set before startup.");
                portableGuard=(Action<string,string>)Delegate.CreateDelegate(typeof(Action<string,string>),method);
                applicationRoot=root;
            }
        }
        public void BeginCapture(string path) {
            lock(gate) {
                if(job==null)throw new ObjectDisposedException("PriorityLaunchJob");
                if(rollback!=null)throw new InvalidOperationException("A failed launch cannot attach a new capture.");
                if(resumed || captureWriter!=null || standardOutput==null || standardError==null)throw new InvalidOperationException("Capture must start once before the redirected launcher resumes.");
                if(!Path.IsPathRooted(path) || path.IndexOf(':',2)>=0)throw new IOException("Invalid capture path.");
                capturePath=Path.GetFullPath(path);
                if(portableGuard!=null)portableGuard(applicationRoot,capturePath);
                for(string item=Path.GetDirectoryName(capturePath);!String.IsNullOrEmpty(item);item=Path.GetDirectoryName(item))
                    if((File.GetAttributes(item)&FileAttributes.ReparsePoint)!=0)throw new IOException("Linked capture storage is excluded.");
                // ServerManager allocates a fresh name for every launch.
                // Refuse any intervening collision, including hard links.
                // Keep one character buffer per shared writer. A second,
                // buffered FileStream could resubmit a failed flush when the
                // other reader next writes or the owner disposes the writer.
                var file=new FileStream(capturePath,FileMode.CreateNew,FileAccess.Write,FileShare.ReadWrite,1);
                try{captureWriter=new StreamWriter(file,new UTF8Encoding(false),4096);}
                catch{file.Dispose();throw;}
                captureStartedUtc=DateTime.UtcNow;captureStartedTimestamp=Stopwatch.GetTimestamp();
                outputReader=new Thread(delegate(){DrainOutput(standardOutput,"stdout");});errorReader=new Thread(delegate(){DrainOutput(standardError,"stderr");});
                outputReader.IsBackground=true;errorReader.IsBackground=true;
                outputReader.Start();errorReader.Start();
            }
        }
        public void CompleteCapture(int timeoutMilliseconds) {
            if(timeoutMilliseconds<0 || timeoutMilliseconds>10000)throw new ArgumentOutOfRangeException("timeoutMilliseconds");
            lock(gate) {
                var clock=Stopwatch.StartNew();
                foreach(var reader in new[]{outputReader,errorReader}) {
                    if(reader!=null && (reader.ThreadState & System.Threading.ThreadState.Unstarted)!=0)continue;
                    int remaining=Math.Max(0,timeoutMilliseconds-(int)clock.ElapsedMilliseconds);
                    if(reader!=null && !reader.Join(remaining))throw new InvalidOperationException("Owned output reader is still draining; capture retained.");
                }
                outputReader=null;errorReader=null;
                lock(outputGate) {if(captureWriter!=null){captureWriter.Dispose();captureWriter=null;}}
            }
        }

        public void Resume() {
            lock(gate) {
                if(job==null)throw new ObjectDisposedException("PriorityLaunchJob");
                if(rollback!=null)throw new InvalidOperationException("A failed launch cannot be resumed.");
                if(resumed)throw new InvalidOperationException("Launcher already resumed.");
                if(standardOutput!=null && captureWriter==null)throw new InvalidOperationException("Redirected output must have an owned capture before resume.");
                if(ResumeThread(thread)==UInt32.MaxValue)throw new Win32Exception(Marshal.GetLastWin32Error(),"Resume owned launcher");
                resumed=true;thread.Dispose();thread=null;
            }
        }
        public PriorityJobIdentity[] Snapshot() {
            lock(gate) {
                if(job==null)throw new ObjectDisposedException("PriorityLaunchJob");
                const int maximum=1024;
                int length=8+IntPtr.Size*maximum;IntPtr buffer=Marshal.AllocHGlobal(length);
                try {
                    int returned;Check(QueryInformationJobObject(job,3,buffer,length,out returned),"Read launch job membership");
                    int assigned=Marshal.ReadInt32(buffer,0),listed=Marshal.ReadInt32(buffer,4);
                    if(assigned>maximum || listed>maximum || assigned>listed)throw new InvalidOperationException("Launch job membership budget exceeded.");
                    var identities=new List<PriorityJobIdentity>();
                    for(int i=0;i<listed;i++) {
                        long raw=Marshal.ReadIntPtr(buffer,8+i*IntPtr.Size).ToInt64();
                        if(raw<=0 || raw>Int32.MaxValue)throw new InvalidOperationException("Invalid owned PID.");
                        using(var candidate=OpenProcess(0x1000|0x100000,false,(int)raw)) {
                            if(candidate.IsInvalid) {int error=Marshal.GetLastWin32Error();if(error==87)continue;throw new Win32Exception(error,"Open job member identity");}
                            bool member;Check(IsProcessInJob(candidate,job,out member),"Recheck job membership");
                            if(!member)continue;
                            uint memberWait=WaitForSingleObject(candidate,0);
                            if(memberWait==0)continue;
                            if(memberWait==UInt32.MaxValue)throw new Win32Exception(Marshal.GetLastWin32Error(),"Read owned member exit state");
                            if(memberWait!=258)throw new InvalidOperationException("Owned member exit state is unconfirmed.");
                            identities.Add(new PriorityJobIdentity {Pid=(int)raw,StartedUtc=Birth(candidate)});
                        }
                    }
                    return identities.ToArray();
                } finally {Marshal.FreeHGlobal(buffer);}
            }
        }
        public void StopOwnedProcesses() {
            lock(gate) {if(job!=null)Check(TerminateJobObject(job,1),"Stop owned launch job");}
        }
        public bool VerifyMember(int pid,long startedUtc) {
            lock(gate) {
                if(job==null)return false;
                using(var candidate=OpenProcess(0x1000|0x100000,false,pid)) {
                    if(candidate.IsInvalid) {int error=Marshal.GetLastWin32Error();if(error==87)return false;throw new Win32Exception(error,"Verify owned job target");}
                    bool member;Check(IsProcessInJob(candidate,job,out member),"Verify target job membership");
                    return member && WaitForSingleObject(candidate,0)==258 && Birth(candidate)==startedUtc;
                }
            }
        }
        // Read only the creation-checked member. A generic java.exe helper is
        // not a server. Never return, persist or log the process command line.
        [DllImport("ntdll.dll")] static extern int NtQueryInformationProcess(SafeFileHandle process,int kind,IntPtr buffer,int length,out int used);
        [DllImport("shell32.dll",CharSet=CharSet.Unicode,ExactSpelling=true)]
        static extern IntPtr CommandLineToArgvW(string line,out int count);
        [DllImport("kernel32.dll")] static extern IntPtr LocalFree(IntPtr memory);
        public bool IsServerJvm(int pid,long startedUtc,string game,string folder,string expectedJar) {
            lock(gate) {
                if(job==null)return false;
                using(var child=OpenProcess(0x1000|0x100000,false,pid)) {
                    bool member;
                    if(child.IsInvalid || !IsProcessInJob(child,job,out member) || !member ||
                       WaitForSingleObject(child,0)!=258 || Birth(child)!=startedUtc)return false;
                    const int size=65536+32;
                    var block=Marshal.AllocHGlobal(size);
                    try {
                        int used,count;
                        // ProcessCommandLineInformation supplies a UNICODE_STRING.
                        if(NtQueryInformationProcess(child,60,block,size,out used)!=0 || used<IntPtr.Size*2 || used>size)return false;
                        int bytes=(ushort)Marshal.ReadInt16(block);
                        var data=Marshal.ReadIntPtr(block,IntPtr.Size);
                        long offset=data.ToInt64()-block.ToInt64();
                        if(bytes==0 || (bytes&1)!=0 || offset<IntPtr.Size*2 || offset>used-bytes)return false;
                        string line=Marshal.PtrToStringUni(data,bytes/2);
                        if(line.IndexOf('\0')>=0)return false;
                        var args=CommandLineToArgvW(line,out count);
                        if(args==IntPtr.Zero)return false;
                        try {
                            var parts=new string[count];
                            for(int i=0;i<count;i++)parts[i]=Marshal.PtrToStringUni(Marshal.ReadIntPtr(args,i*IntPtr.Size));
                            return MatchesServerJvm(parts,game,folder,expectedJar) && WaitForSingleObject(child,0)==258;
                        } finally { LocalFree(args); }
                    } finally { Marshal.FreeHGlobal(block); }
                }
            }
        }
        static bool MatchesServerJvm(string[] args,string game,string folder,string expectedJar) {
            var compare=StringComparison.OrdinalIgnoreCase;
            bool mc=String.Equals(game,"Minecraft",compare);
            string root=Path.GetFullPath(folder).TrimEnd('\\')+"\\";
            for(int i=1;i<args.Length;i++) {
                string a=args[i];
                if(a=="-cp" || a=="-classpath" || a=="--class-path" || a=="--add-opens" || a=="--add-exports" || a=="--module-path") {i++;continue;}
                if(a=="-version" || a=="--version" || a=="-help" || a=="--help" || a=="--dry-run" || a=="-m" || a=="--module")return false;
                if(a=="-jar") {
                    if(++i==args.Length)return false;
                    string jar=Path.GetFullPath(Path.Combine(root,args[i]));
                    if(!jar.StartsWith(root,compare))return false;
                    if(!String.IsNullOrEmpty(expectedJar))return jar.Equals(Path.GetFullPath(Path.Combine(root,expectedJar)),compare);
                    var name=Path.GetFileName(jar);
                    if(String.Equals(game,"Hytale",compare))return name.Equals("HytaleServer.jar",compare);
                    return mc && System.Text.RegularExpressions.Regex.IsMatch(name,
                        @"(?i)^(?!(?:.*[._ -])?(?:installer|sources?|javadoc)(?:[._ -]|$))(?:server|minecraft[_-]server|paper|spigot|purpur|fabric-server(?:-launch)?|(?:neo)?forge(?:-server)?)(?:[._-][\w.+ -]+)?\.jar\z");
                }
                if(a.StartsWith("@",StringComparison.Ordinal)) {
                    if(!mc)return false;
                    string file=Path.GetFullPath(Path.Combine(root,a.Substring(1)));
                    if(file.Equals(root+"user_jvm_args.txt",compare))continue;
                    return file.StartsWith(root+"libraries\\",compare) && Path.GetFileName(file).Equals("win_args.txt",compare);
                }
                if(a.StartsWith("-",StringComparison.Ordinal))continue;
                if(mc)return a=="net.minecraft.server.Main" || a=="net.fabricmc.loader.impl.launch.server.FabricServerLauncher";
                return String.Equals(game,"ProjectZomboid",compare) && a=="zombie.network.GameServer";
            }
            return false;
        }
        void Release() {
            var setupError=ReleaseSetupResources();if(setupError!=null)throw setupError;
            if(CaptureReadersRunning)CompleteCapture(5000);
            else CompleteCapture(0);
            if(standardOutput!=null){standardOutput.Dispose();standardOutput=null;}
            if(standardError!=null){standardError.Dispose();standardError=null;}
            if(thread!=null){thread.Dispose();thread=null;}
            if(StandardInput!=null){StandardInput.Dispose();StandardInput=null;}
            if(failedProcess!=null){failedProcess.Dispose();failedProcess=null;}
            if(RootProcess!=null){RootProcess.Dispose();RootProcess=null;}
            if(job!=null){job.Dispose();job=null;}
        }
        public void Dispose() {
            lock(gate) {
                if(IsDisposed)return;
                if(rollback!=null && rollback.ProcessCreated && !rollback.ExitObserved)throw new InvalidOperationException("Failed launch exit is unconfirmed; use explicit rollback before release.");
                if(failedProcess!=null&&!failedProcess.IsInvalid && WaitForSingleObject(failedProcess,0)!=0)throw new InvalidOperationException("Failed launch exit is unconfirmed; exact owner retained.");
                if(job!=null&&!job.IsInvalid && Snapshot().Length!=0)throw new InvalidOperationException("Owned processes must stop before releasing launch ownership.");
                Release();
            }
        }
    }
}
