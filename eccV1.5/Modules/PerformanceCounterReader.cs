using System;
using System.Collections.Generic;
using System.Collections;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
// Windows PowerShell's C# compiler predates nullable reference annotations.
#if NET
using DiagnosticFacts = System.Collections.Generic.Dictionary<string, object?>;
#else
using DiagnosticFacts = System.Collections.Generic.Dictionary<string, object>;
#endif

namespace Ecc {
    public enum CounterReadingState { Baseline, Valid, Unavailable }
    public sealed class CounterReading {
        public readonly string Metric, Detail;
        public readonly double? Value;
        public readonly CounterReadingState State;
        public CounterReading(string metric,double? value,CounterReadingState state,string detail) {Metric=metric;Value=value;State=state;Detail=detail;}
    }
    public interface IPerformanceCounterApi {
        uint Open(out IntPtr query);
        uint AddEnglish(IntPtr query,string path,out IntPtr counter);
        uint Collect(IntPtr query);
        uint Read(IntPtr counter,out uint status,out double value);
        uint Close(IntPtr query);
    }
    public sealed class NativePerformanceCounterApi : IPerformanceCounterApi {
        [StructLayout(LayoutKind.Explicit,Size=16)]
        public struct FormattedValue {[FieldOffset(0)]public uint Status;[FieldOffset(8)]public double Value;}
        [DllImport("pdh.dll",CharSet=CharSet.Unicode,ExactSpelling=true)]static extern uint PdhOpenQueryW(IntPtr source,UIntPtr data,out IntPtr query);
        [DllImport("pdh.dll",CharSet=CharSet.Unicode,ExactSpelling=true)]static extern uint PdhAddEnglishCounterW(IntPtr query,string path,UIntPtr data,out IntPtr counter);
        [DllImport("pdh.dll",ExactSpelling=true)]static extern uint PdhCollectQueryData(IntPtr query);
        [DllImport("pdh.dll",ExactSpelling=true)]static extern uint PdhGetFormattedCounterValue(IntPtr counter,uint format,out uint type,out FormattedValue value);
        [DllImport("pdh.dll",ExactSpelling=true)]static extern uint PdhCloseQuery(IntPtr query);
        public uint Open(out IntPtr query){return PdhOpenQueryW(IntPtr.Zero,UIntPtr.Zero,out query);}
        public uint AddEnglish(IntPtr query,string path,out IntPtr counter){return PdhAddEnglishCounterW(query,path,UIntPtr.Zero,out counter);}
        public uint Collect(IntPtr query){return PdhCollectQueryData(query);}
        public uint Read(IntPtr counter,out uint status,out double value){uint type;FormattedValue result;uint code=PdhGetFormattedCounterValue(counter,0x200|0x8000,out type,out result);status=result.Status;value=result.Value;return code;}
        public uint Close(IntPtr query){return PdhCloseQuery(query);}
    }
    // One metrics-worker thread owns this object. Publish ownership before
    // ConfigureDrives: startup/cleanup failures deliberately retain the query.
    public sealed class PerformanceCounterReader : IDisposable {
        public const uint InvalidData=0xC0000BC6, InvalidCounterData=0xC0000BBA, NoInstance=0x800007D1;
        private sealed class Entry {
            internal readonly string Metric;
            internal readonly IntPtr Handle;
            internal readonly int Kind;
            internal bool Primed,Seen;
            internal Entry(string metric,IntPtr handle,int kind){Metric=metric;Handle=handle;Kind=kind;}
        }
        private readonly IPerformanceCounterApi api;
        private readonly int thread=Thread.CurrentThread.ManagedThreadId;
        public int OwnerThreadId {get{return thread;}}
        private readonly List<Entry> entries=new List<Entry>();
        private IntPtr query;
        private string signature=String.Empty;
        private bool configured,disposed,cleanupPending;
        private readonly string ownerId=Guid.NewGuid().ToString("N");
        private readonly DateTime createdUtc=DateTime.UtcNow;
        private readonly long createdTicks=Stopwatch.GetTimestamp();
        private long configurePasses,configureReturned,configureReused,queryAcquisitions;
        private long closeAttempts,closeApiReturned,closeAcknowledged,queryReferencesRemoved,counterEntriesRemoved,closeFailures,failureEpisodes,recoveredCloses;
        private long pendingSince;
        private long queryAcquiredTicks;
        private DateTime? queryAcquiredUtc;
        private int? configuredDrives;
        private uint? lastCloseCode;
        private DateTime? closeStartedUtc,closeEndedUtc;
        private double? closeMs,episodeElapsedMs;
        private string closeOrigin="none",closeOutcome="not_attempted",closeErrorKind="none";
        public bool CleanupPending {get{return cleanupPending;}}
        public bool HasResources {get{return query!=IntPtr.Zero;}}
        public int CounterCount {get{return entries.Count;}}
        public string LastError {get;private set;}
        public PerformanceCounterReader(IPerformanceCounterApi api){if(api==null)throw new ArgumentNullException("api");this.api=api;LastError="";}
        private void Check(){if(Thread.CurrentThread.ManagedThreadId!=thread)throw new InvalidOperationException("Performance counters belong to another worker thread.");if(disposed)throw new ObjectDisposedException("PerformanceCounterReader");}
        private static string Error(string operation,uint code){return operation+" failed: 0x"+code.ToString("X8");}
        private void Release(string origin) {
            if(query==IntPtr.Zero)return;
            // Bookkeeping only: native logging stays at the existing collector.
            // A failed Close retains query/entries and the original private
            // error. API return, API acknowledgement and wrapper clearing are
            // separate observations, never a physical-release assertion.
            long started=Stopwatch.GetTimestamp();bool wasPending=cleanupPending;
            closeAttempts++;closeStartedUtc=DateTime.UtcNow;closeOrigin=origin;lastCloseCode=null;
            try{
                uint code;
                try{code=api.Close(query);closeApiReturned++;lastCloseCode=code;}
                catch(Exception error){NoteCloseFailure("exception",started);LastError="Counter query cleanup failed: "+error.Message;throw new InvalidOperationException(LastError,error);}
                if(code!=0){NoteCloseFailure("api_error",started);LastError=Error("Counter query cleanup",code);throw new InvalidOperationException(LastError);}
                closeAcknowledged++;
                int removed=entries.Count;
                query=IntPtr.Zero;entries.Clear();configured=false;signature=String.Empty;cleanupPending=false;configuredDrives=null;
                queryAcquiredTicks=0;queryAcquiredUtc=null;
                queryReferencesRemoved++;counterEntriesRemoved+=removed;closeOutcome="acknowledged";closeErrorKind="none";
                if(wasPending)recoveredCloses++;
            }finally{
                long ended=Stopwatch.GetTimestamp();closeEndedUtc=DateTime.UtcNow;closeMs=(ended-started)*1000.0/Stopwatch.Frequency;
                episodeElapsedMs=(ended-(pendingSince==0?started:pendingSince))*1000.0/Stopwatch.Frequency;
                if(!cleanupPending)pendingSince=0;
            }
        }
        private void NoteCloseFailure(string kind,long started){
            if(!cleanupPending){failureEpisodes++;pendingSince=started;}
            cleanupPending=true;closeFailures++;closeOutcome="retained";closeErrorKind=kind;
        }
        // Creator-thread-only, passive scalar copy. It works after successful
        // Dispose so the caller can publish final clearing evidence without
        // retaining another native owner. No counter/path/entry walk or API call.
        public IDictionary GetDiagnosticRetention(){
            int caller=Thread.CurrentThread.ManagedThreadId;
            if(caller!=thread)return new Dictionary<string,object>{{"status","wrong_thread"},{"ownerManagedThreadId",thread},{"callingManagedThreadId",caller}};
            long started=Stopwatch.GetTimestamp();DateTime utc=DateTime.UtcNow;
            var facts=new DiagnosticFacts{{"status","available"},{"ownerId",ownerId},{"ownerManagedThreadId",thread},{"callingManagedThreadId",caller},
                {"queryReferences",query==IntPtr.Zero?0:1},{"trackedCounterEntries",entries.Count},{"counterEntryStorageCapacity",entries.Capacity},{"configuredDriveCount",configuredDrives.HasValue?(object)configuredDrives.Value:null},{"entryCapacity",null},
                {"queryAcquiredAtUtc",queryAcquiredUtc.HasValue?(object)queryAcquiredUtc.Value.ToString("o"):null},{"queryAgeMs",query!=IntPtr.Zero && queryAcquiredTicks!=0?(object)((started-queryAcquiredTicks)*1000.0/Stopwatch.Frequency):null},
                {"configured",configured},{"disposed",disposed},{"cleanupPending",cleanupPending},{"configurePasses",configurePasses},{"configureReturned",configureReturned},{"configureReused",configureReused},
                {"queryAcquisitions",queryAcquisitions},{"closeAttempts",closeAttempts},{"closeApiReturned",closeApiReturned},{"closeAcknowledged",closeAcknowledged},
                {"queryReferencesRemoved",queryReferencesRemoved},{"counterEntriesRemoved",counterEntriesRemoved},{"closeFailures",closeFailures},{"failureEpisodes",failureEpisodes},{"recoveredCloses",recoveredCloses},
                {"lastCloseOrigin",closeOrigin},{"lastCloseOutcome",closeOutcome},{"lastCloseErrorKind",closeErrorKind},{"lastCloseCode",lastCloseCode.HasValue?(object)(long)lastCloseCode.Value:null},
                {"closeStartedAtUtc",closeStartedUtc.HasValue?(object)closeStartedUtc.Value.ToString("o"):null},{"closeEndedAtUtc",closeEndedUtc.HasValue?(object)closeEndedUtc.Value.ToString("o"):null},
                {"closeMs",closeMs.HasValue?(object)closeMs.Value:null},{"episodeElapsedMs",episodeElapsedMs.HasValue?(object)episodeElapsedMs.Value:null},
                {"pendingAgeMs",cleanupPending && pendingSince!=0?(object)((started-pendingSince)*1000.0/Stopwatch.Frequency):null},
                {"createdAtUtc",createdUtc.ToString("o")},{"ownerAgeMs",(started-createdTicks)*1000.0/Stopwatch.Frequency},{"startedAtUtc",utc.ToString("o")}};
            facts["endedAtUtc"]=DateTime.UtcNow.ToString("o");facts["captureMs"]=(Stopwatch.GetTimestamp()-started)*1000.0/Stopwatch.Frequency;
            return facts;
        }
        private void Add(string metric,string path,int kind) {
            IntPtr handle;uint code=api.AddEnglish(query,path,out handle);
            if(code!=0 || handle==IntPtr.Zero){LastError=Error("Adding "+metric,code);throw new InvalidOperationException(LastError);}
            entries.Add(new Entry(metric,handle,kind));
        }
        public bool ConfigureDrives(string[] drives) {
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="failed";
            try {
                var result=ConfigureDrivesCore(drives);
                outcome=result?"completed":String.Empty;
                return result;
            } finally {
                if(outcome.Length!=0)try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("PerformanceCounterReader.cs","Configure the CPU and drive counters for performance monitoring",
                        "ECC could not configure the requested counters. Check drive letters and Windows performance counter availability, then restart monitoring.",started,outcome);
                } catch { }
            }
        }
        private bool ConfigureDrivesCore(string[] drives) {
            Check();if(drives==null)throw new ArgumentNullException("drives");
            var names=new SortedSet<string>(StringComparer.Ordinal);
            foreach(string input in drives){
                string name=input==null?"":input.TrimEnd('\\').ToUpperInvariant();
                if(name.Length!=2 || name[0]<'A' || name[0]>'Z' || name[1]!=':')throw new ArgumentException("A drive-letter root is required.");
                names.Add(name);
            }
            string next=String.Join("|",new List<string>(names).ToArray());
            configurePasses++;
            if(configured && !cleanupPending && next==signature){configureReused++;configureReturned++;return false;}
            Release("reconfigure"); // Failed close retains ownership; never open another query.
            uint code;
            // An error (or exception) can still return an owned query pointer.
            // Count acquisition by the actual retained reference, not success.
            try{code=api.Open(out query);}finally{if(query!=IntPtr.Zero){queryAcquisitions++;queryAcquiredTicks=Stopwatch.GetTimestamp();queryAcquiredUtc=DateTime.UtcNow;}}
            if(code!=0 || query==IntPtr.Zero){LastError=Error("Opening counter query",code);throw new InvalidOperationException(LastError);}
            Add("cpu.percent",@"\Processor(_Total)\% Processor Time",0);
            foreach(string name in names){
                string path=@"\LogicalDisk("+name+")\\";
                Add("disk."+name+".busy.percent",path+"% Idle Time",1);
                Add("disk."+name+".read.bytes_per_second",path+"Disk Read Bytes/sec",2);
                Add("disk."+name+".write.bytes_per_second",path+"Disk Write Bytes/sec",2);
            }
            configured=true;signature=next;configuredDrives=names.Count;configureReturned++;LastError="";return true;
        }
        public CounterReading[] Sample() {
            Check();if(!configured || cleanupPending)throw new InvalidOperationException("Counter query is not configured or cleanup is pending; retained resources require cleanup.");
            uint collected;string collectError="";
            try{collected=api.Collect(query);if(collected!=0)collectError=Error("Collecting counters",collected);}
            catch(Exception error){collectError="Collecting counters failed: "+error.Message;}
            var result=new List<CounterReading>();
            foreach(var entry in entries){
                CounterReadingState state=CounterReadingState.Unavailable;double? value=null;string detail=collectError;
                if(collectError.Length==0){
                    try {
                        uint status;double raw;uint code=api.Read(entry.Handle,out status,out raw);bool first=!entry.Seen;entry.Seen=true;
                        if(code==0 && status<=1 && !Double.IsNaN(raw) && !Double.IsInfinity(raw) && raw>=0 && (entry.Kind!=0 || raw<=100)) {
                            if(entry.Primed){state=CounterReadingState.Valid;value=entry.Kind==1?100-Math.Min(100,raw):raw;}
                            else{state=CounterReadingState.Baseline;detail="Waiting for a second valid counter observation.";}
                            entry.Primed=true;
                        }else if(first && code==InvalidData && status==InvalidCounterData){
                            state=CounterReadingState.Baseline;detail="Waiting for a second counter observation.";entry.Primed=true;
                        }else{detail=code==0 && status<=1?entry.Metric+" returned invalid numeric data.":Error(entry.Metric,code)+"; data status 0x"+status.ToString("X8");entry.Primed=false;}
                    }catch(Exception error){detail=entry.Metric+" failed: "+error.Message;entry.Primed=false;}
                }else{entry.Primed=false;}
                result.Add(new CounterReading(entry.Metric,value,state,detail));
            }
            var errors=new List<string>();foreach(var reading in result)if(reading.State==CounterReadingState.Unavailable)errors.Add(reading.Detail);
            LastError=collectError.Length>0?collectError:String.Join("; ",errors.ToArray());return result.ToArray();
        }
        public void Dispose(){if(disposed)return;Check();Release("dispose");disposed=true;LastError="";}
    }
}
