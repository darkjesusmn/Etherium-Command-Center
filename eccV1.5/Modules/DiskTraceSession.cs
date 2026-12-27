using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace Ecc {
    // Optional native callback. Classic and standalone fixtures have no desktop dependency.
    internal static class DiskTiming {
        internal static readonly Action<string,long,bool> Report =
            AppDomain.CurrentDomain.GetData("Ecc.SamplerReport") as Action<string,long,bool>;
    }
    // Immutable numeric observations only. A supplied counter (including zero)
    // is neither a successful API result nor a delivery certificate. Keep source
    // scopes separate: session and header losses may describe the same events.
    public sealed class DiskTraceLossObservation {
        public readonly string Source, Phase, Status, ErrorKind;
        public readonly uint? ApiError, EventsLost, RealTimeBuffersLost, LogBuffersLost, BuffersWritten, HeaderBuffersLost, BuffersRead;
        public readonly DateTime StartedAtUtc, EndedAtUtc;
        public readonly double ExecutionMs;
        public readonly int CallingManagedThreadId;
        public bool DeliveryCertified {get{return false;}}
        public bool? HasReportedLoss {get{return EventsLost.HasValue ? (bool?)(EventsLost.Value!=0 || RealTimeBuffersLost.GetValueOrDefault()!=0 || LogBuffersLost.GetValueOrDefault()!=0 || HeaderBuffersLost.GetValueOrDefault()!=0) : null;}}
        internal DiskTraceLossObservation(string source,string phase,string status,string kind,uint? error,DiskTraceStatistics stats,uint? read,uint? headerLost,DateTime utc,long qpc) {
            Source=source;Phase=phase;Status=status;ErrorKind=kind;ApiError=error;
            if(stats!=null){EventsLost=stats.EventsLost;RealTimeBuffersLost=stats.RealTimeBuffersLost;LogBuffersLost=stats.LogBuffersLost;BuffersWritten=stats.BuffersWritten;}
            BuffersRead=read;HeaderBuffersLost=headerLost;
            if(read.HasValue){RealTimeBuffersLost=null;LogBuffersLost=null;BuffersWritten=null;}
            StartedAtUtc=utc;EndedAtUtc=DateTime.UtcNow;ExecutionMs=(Stopwatch.GetTimestamp()-qpc)*1000.0/Stopwatch.Frequency;CallingManagedThreadId=Thread.CurrentThread.ManagedThreadId;
        }
        internal Dictionary<string,object> Metadata(){return new Dictionary<string,object>{{"source",Source},{"phase",Phase},{"status",Status},{"errorKind",ErrorKind},{"apiError",ApiError},{"eventsLost",EventsLost},{"realTimeBuffersLost",RealTimeBuffersLost},{"logBuffersLost",LogBuffersLost},{"buffersWritten",BuffersWritten},{"headerBuffersLost",HeaderBuffersLost},{"buffersRead",BuffersRead},{"hasReportedLoss",HasReportedLoss},{"deliveryCertified",false},{"startedAtUtc",StartedAtUtc.ToString("o")},{"endedAtUtc",EndedAtUtc.ToString("o")},{"executionMs",ExecutionMs},{"callingManagedThreadId",CallingManagedThreadId}};}
    }
    public sealed class DiskTraceLossSnapshot {
        public readonly string Source;
        public readonly DiskTraceLossObservation Latest, LastSupplied, FirstReportedLoss, FirstFailure;
        internal DiskTraceLossSnapshot(string source,DiskTraceLossObservation latest,DiskTraceLossObservation supplied,DiskTraceLossObservation loss,DiskTraceLossObservation failure){Source=source;Latest=latest;LastSupplied=supplied;FirstReportedLoss=loss;FirstFailure=failure;}
        public Dictionary<string,object> ToMetadata(){return new Dictionary<string,object>{{"source",Source},{"latest",Latest==null?null:Latest.Metadata()},{"lastSupplied",LastSupplied==null?null:LastSupplied.Metadata()},{"firstReportedLoss",FirstReportedLoss==null?null:FirstReportedLoss.Metadata()},{"firstFailure",FirstFailure==null?null:FirstFailure.Metadata()}};}
    }
    // Four fixed references per source, not a growing observation history. The
    // first supplied header and its first loss suffice; healthy buffer callbacks
    // thereafter do not allocate snapshots or perform logging/REC callbacks.
    internal sealed class DiskTraceLossSlot {
        readonly object gate=new object();readonly string source,phase;
        DiskTraceLossObservation latest,supplied,loss,failure;
        internal DiskTraceLossSlot(string source,string phase){this.source=source;this.phase=phase;}
        internal void Record(string status,string kind,uint? error,DiskTraceStatistics stats,DateTime utc,long qpc){lock(gate){Accept(new DiskTraceLossObservation(source,phase,status,kind,error,stats,null,null,utc,qpc));}}
        internal void Header(uint read,uint events,uint buffers){lock(gate){if(latest!=null && events==0 && buffers==0)return;Accept(new DiskTraceLossObservation(source,phase,"available","none",null,new DiskTraceStatistics(events,0,0,0),read,buffers,DateTime.UtcNow,Stopwatch.GetTimestamp()));}}
        void Accept(DiskTraceLossObservation value){latest=value;if(value.EventsLost.HasValue)supplied=value;if(value.HasReportedLoss==true && loss==null)loss=value;if((value.Status=="api_error" || value.Status=="exception") && failure==null)failure=value;}
        internal DiskTraceLossSnapshot Snapshot(){lock(gate){return new DiskTraceLossSnapshot(source,latest,supplied,loss,failure);}}
    }
    public enum DiskTraceState { NotStarted, Unavailable, SessionStarted, CleanupPending, Stopped }
    public sealed class DiskTraceStatistics {
        public readonly uint EventsLost, RealTimeBuffersLost, LogBuffersLost, BuffersWritten;
        public DiskTraceStatistics(uint eventsLost, uint realTimeLost, uint logLost, uint written) {
            EventsLost = eventsLost; RealTimeBuffersLost = realTimeLost; LogBuffersLost = logLost; BuffersWritten = written;
        }
        public bool HasLoss { get { return EventsLost != 0 || RealTimeBuffersLost != 0 || LogBuffersLost != 0; } }
    }
    // Separate session and consumer handles: CloseTrace never releases StartTrace's handle.
    public interface IDiskTraceSessionApi {
        bool Supported { get; }
        uint Start(string name, Guid sessionGuid, out ulong handle);
        uint Stop(ulong handle, string ownedName);
        uint Query(ulong handle, string ownedName, out DiskTraceStatistics statistics);
    }
    public interface IDiskTraceConsumer : IDisposable {
        void RequestStop();
        bool WaitForStop(int milliseconds);
    }
    public interface IDiskTraceSealApi {
        uint StopWithStatistics(ulong handle, string ownedName, out DiskTraceStatistics statistics);
    }
    public interface IDiskTraceFlushApi {
        uint FlushWithStatistics(ulong handle,string ownedName,out DiskTraceStatistics statistics);
    }
    public sealed class DiskTraceFlushObservation {
        public readonly long StartedQpc,CompletedQpc;
        public readonly DiskTraceStatistics Statistics;
        public bool ConsumerDeliveryCertified {get{return false;}}
        internal DiskTraceFlushObservation(long start,long end,DiskTraceStatistics statistics){StartedQpc=start;CompletedQpc=end;Statistics=statistics;}
    }
    public interface IDiskTraceNaturalConsumer {
        void ExpectSessionEnd();
        bool NaturalEndDelivered { get; }
    }
    public sealed class DiskTraceSession : IDisposable {
        private readonly object gate = new object();
        private readonly IDiskTraceSessionApi api;
        private ulong sessionHandle;
        private IDiskTraceConsumer consumer;
        private DiskTraceState state = DiskTraceState.NotStarted;
        private string detail = "";
        private uint lastError;
        private bool drainStopCompleted, transportDrained;
        private DiskTraceStatistics finalStatistics;
        private long sealStartedQpc, sealCompletedQpc;
        private readonly DiskTraceLossSlot queryLoss=new DiskTraceLossSlot("session_query","query"),flushLoss=new DiskTraceLossSlot("session_flush","flush"),sealLoss=new DiskTraceLossSlot("final_seal","seal"),cleanupLoss=new DiskTraceLossSlot("cleanup_stop","cleanup");
        public DiskTraceLossSnapshot[] GetLossSnapshot(){return new[]{queryLoss.Snapshot(),flushLoss.Snapshot(),sealLoss.Snapshot(),cleanupLoss.Snapshot()};}
        private delegate uint StatisticsCall(out DiskTraceStatistics statistics);
        private uint ObserveLossCall(DiskTraceLossSlot slot,StatisticsCall call,out DiskTraceStatistics statistics) {
            statistics=null;DateTime utc=DateTime.UtcNow;long qpc=Stopwatch.GetTimestamp();string status="exception",kind="other";uint? nativeError=null;
            try{uint code=call(out statistics);nativeError=code==0?(uint?)null:code;status=code!=0?"api_error":statistics==null?"missing":"available";kind=code!=0?"native":"none";return code;}
            catch(Exception error){kind=error is IOException?"io":error is InvalidOperationException?"invalid_operation":"other";throw;}
            finally{try{slot.Record(status,kind,nativeError,statistics,utc,qpc);}catch{}} // Observation failure cannot replace the original API error.
        }
        public readonly string Name;
        public readonly Guid SessionGuid;
        public DiskTraceSession() : this(new WindowsDiskTraceSessionApi()) { }
        public DiskTraceSession(IDiskTraceSessionApi backend) {
            if (backend == null) throw new ArgumentNullException("backend");
            api = backend; SessionGuid = Guid.NewGuid();
            using (var process = Process.GetCurrentProcess()) Name = "ECC-Disk-" + process.Id + "-" + SessionGuid.ToString("N");
        }
        public DiskTraceState State { get { lock (gate) { return state; } } }
        public string Detail { get { lock (gate) { return detail; } } }
        public uint LastError { get { lock (gate) { return lastError; } } }
        public bool OwnsSession { get { lock (gate) { return sessionHandle != 0; } } }
        public bool OwnsConsumer { get { lock (gate) { return consumer != null; } } }
        public bool TransportDrained { get { lock (gate) { return transportDrained; } } }
        public DiskTraceStatistics FinalStatistics { get { lock (gate) { return finalStatistics; } } }
        // Bracket the controller stop, excluding the later consumer drain delay
        // from a physical measurement's denominator.
        public long SealStartedQpc { get { lock (gate) { return sealStartedQpc; } } }
        public long SealCompletedQpc { get { lock (gate) { return sealCompletedQpc; } } }
        // Finite capture only. Successful transport drain is NOT verified process
        // attribution, correlation completeness, or an ongoing live watermark.
        public bool TryDrainTransport(int milliseconds) {
            if (milliseconds < 0 || milliseconds > 5000) throw new ArgumentException("Invalid bounded transport wait.");
            lock (gate) {
                if (transportDrained) return true;
                var sealApi = api as IDiskTraceSealApi;
                var natural = consumer as IDiskTraceNaturalConsumer;
                if (sealApi == null || natural == null || consumer == null) throw new InvalidOperationException("Owned session/reader cannot certify finite transport drain.");
                if (!drainStopCompleted) {
                    if (sessionHandle == 0) throw new InvalidOperationException("No owned session remains to seal.");
                    natural.ExpectSessionEnd();
                    DiskTraceStatistics statistics;
                    long beforeStop = Stopwatch.GetTimestamp();
                    uint error = ObserveLossCall(sealLoss,delegate(out DiskTraceStatistics s){return sealApi.StopWithStatistics(sessionHandle,Name,out s);},out statistics); lastError = error;
                    long afterStop = Stopwatch.GetTimestamp();
                    if (error == 0 || error == 4201 || error == 234) {
                        sessionHandle = 0; drainStopCompleted = true;
                        finalStatistics = error == 0 ? statistics : null;
                        if (error == 0) { sealStartedQpc = beforeStop; sealCompletedQpc = afterStop; }
                        state = DiskTraceState.CleanupPending;
                    }
                    if (error != 0) { detail = "Finite trace stop failed (" + error + "); no delivery certificate."; throw new Win32Exception((int)error, detail); }
                }
                if (!consumer.WaitForStop(milliseconds)) { detail = "Waiting for final native callbacks; reader ownership retained."; return false; }
                transportDrained = natural.NaturalEndDelivered && finalStatistics != null && !finalStatistics.HasLoss;
                detail = transportDrained ? "Finite transport drained without reported loss; attribution and interval validation remain required." : "Finite transport is incomplete or lost events; disk measurements unavailable.";
                return transportDrained;
            }
        }
        public bool TryStart() {
            var report = DiskTiming.Report;
            if (report == null) return TryStartCore();
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = TryStartCore();
                failed = !value;
                return value;
            } finally { report("Sampler.DiskTraceSession", started, failed); }
        }
        private bool TryStartCore() {
            lock (gate) {
                if (state == DiskTraceState.SessionStarted) return true;
                if (state != DiskTraceState.NotStarted) throw new InvalidOperationException("Create a new trace owner after shutdown or an unavailable start.");
                if (!api.Supported) { state = DiskTraceState.Unavailable; detail = "Disk tracing requires supported 64-bit Windows 8/Server 2012 or later."; return false; }
                ulong handle = 0;
                try {
                    uint error = api.Start(Name, SessionGuid, out handle); lastError = error;
                    if (error != 0) {
                        // Failed StartTrace does not establish ownership, even if an
                        // existing session has the same name. Never stop by name as a fallback.
                        state = DiskTraceState.Unavailable;
                        detail = error == 5 ? "Disk tracing unavailable: Windows denied trace-session permission (5). CPU/RAM collection can continue." :
                            "Disk trace start failed (" + error + "): " + new Win32Exception((int)error).Message;
                        return false;
                    }
                    if (handle == 0) throw new InvalidOperationException("Successful trace start returned an invalid session handle.");
                    sessionHandle = handle; state = DiskTraceState.SessionStarted;
                    detail = "Session owned; native event consumer and delivery validation are required before publishing disk metrics.";
                    return true;
                } catch {
                    state = DiskTraceState.Unavailable; detail = "Disk trace session start raised an exception."; throw;
                }
            }
        }
        public void AttachConsumer(IDiskTraceConsumer ownedConsumer) {
            if (ownedConsumer == null) throw new ArgumentNullException("ownedConsumer");
            lock (gate) {
                if (state != DiskTraceState.SessionStarted || consumer != null) throw new InvalidOperationException("Trace consumer cannot be attached in this state.");
                // Attach before opening the consumer or starting its native thread.
                consumer = ownedConsumer;
            }
        }
        public DiskTraceStatistics Query() {
            lock (gate) {
                if (sessionHandle == 0) throw new InvalidOperationException("No owned disk trace session.");
                DiskTraceStatistics statistics; uint error = ObserveLossCall(queryLoss,delegate(out DiskTraceStatistics s){return api.Query(sessionHandle,Name,out s);},out statistics);
                if (error != 0) { lastError = error; detail = "Disk trace status query failed (" + error + ")."; throw new Win32Exception((int)error, detail); }
                if (statistics == null) throw new InvalidOperationException("Disk trace query returned no statistics.");
                return statistics;
            }
        }
        public bool TryGetDeliveredBoundary(out long boundary) {
            lock (gate) {
                boundary = 0;
                var reader = consumer as DiskTraceConsumer;
                if (state != DiskTraceState.SessionStarted || sessionHandle == 0 || reader == null || drainStopCompleted) return false;
                long observed;
                if (!reader.TryGetOrderedBoundary(out observed)) return false;
                // Counters are checked AFTER the observed ordered callback. Any
                // reported loss invalidates the stream, including idle intervals.
                var statistics = Query();
                if (statistics.HasLoss) throw new InvalidDataException("Disk trace reports loss; delivered intervals are unavailable.");
                long verified;
                if (!reader.TryGetOrderedBoundary(out verified) || verified < observed) return false;
                boundary = observed; return true;
            }
        }
        // A flush requests buffer delivery, but cannot certify that all consumer
        // callbacks have completed. Never use this observation alone for rates.
        public DiskTraceFlushObservation ObserveFlush() {
            lock(gate){
                if(state!=DiskTraceState.SessionStarted || sessionHandle==0 || drainStopCompleted)throw new InvalidOperationException("No running owned session to flush.");
                var flushApi=api as IDiskTraceFlushApi;
                if(flushApi==null)throw new InvalidOperationException("Trace backend does not support flush observations.");
                DiskTraceStatistics statistics;long start=Stopwatch.GetTimestamp();
                uint error=ObserveLossCall(flushLoss,delegate(out DiskTraceStatistics s){return flushApi.FlushWithStatistics(sessionHandle,Name,out s);},out statistics);long end=Stopwatch.GetTimestamp();lastError=error;
                if(error!=0){detail="Owned disk trace flush failed ("+error+"); no delivery certificate.";throw new Win32Exception((int)error,detail);}
                if(statistics==null)throw new InvalidOperationException("Trace flush returned no statistics.");
                detail=statistics.HasLoss?"Flushed trace reports loss; continuous intervals unavailable.":"Flush observed; consumer interval delivery remains unverified.";
                return new DiskTraceFlushObservation(start,end,statistics);
            }
        }
        public void Dispose() {
            lock (gate) {
                if (state == DiskTraceState.Stopped) return;
                var errors = new List<string>();
                if (sessionHandle != 0) {
                    try {
                        DiskTraceStatistics unused;
                        uint error = ObserveLossCall(cleanupLoss,delegate(out DiskTraceStatistics s){s=null;return api.Stop(sessionHandle,Name);},out unused); lastError = error;
                        if (error == 0 || error == 4201 || error == 234) sessionHandle = 0; // MORE_DATA also confirms stopped, but is not a delivery certificate.
                        else errors.Add("Trace session stop failed (" + error + "); ownership retained.");
                    } catch (Exception error) { errors.Add("Trace session stop: " + error.Message); }
                }
                if (consumer != null) {
                    try {
                        consumer.RequestStop();
                        if (!consumer.WaitForStop(250)) throw new InvalidOperationException("Trace consumer is still draining; ownership retained.");
                        consumer.Dispose(); consumer = null;
                    } catch (Exception error) { errors.Add("Trace consumer cleanup: " + error.Message); }
                }
                if (errors.Count != 0) {
                    state = DiskTraceState.CleanupPending; detail = String.Join(" ", errors.ToArray());
                    throw new InvalidOperationException(detail);
                }
                state = DiskTraceState.Stopped; detail = "Owned trace session and consumer are stopped.";
            }
        }
    }
    public sealed class WindowsDiskTraceSessionApi : IDiskTraceSessionApi, IDiskTraceSealApi, IDiskTraceFlushApi {
        [StructLayout(LayoutKind.Sequential)]
        private struct Wnode {
            internal uint BufferSize, ProviderId;
            internal ulong HistoricalContext;
            internal long TimeStamp;
            internal Guid Guid;
            internal uint ClientContext, Flags;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct Properties {
            internal Wnode Wnode;
            internal uint BufferSize, MinimumBuffers, MaximumBuffers, MaximumFileSize, LogFileMode, FlushTimer, EnableFlags;
            internal int AgeLimit;
            internal uint NumberOfBuffers, FreeBuffers, EventsLost, BuffersWritten, LogBuffersLost, RealTimeBuffersLost;
            internal IntPtr LoggerThreadId;
            internal uint LogFileNameOffset, LoggerNameOffset;
        }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct VersionInfo {
            internal uint Size, Major, Minor, Build, Platform;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)] internal string ServicePack;
        }
        [DllImport("ntdll.dll", CharSet = CharSet.Unicode)] private static extern int RtlGetVersion(ref VersionInfo version);
        [DllImport("advapi32.dll", EntryPoint = "StartTraceW", CharSet = CharSet.Unicode)]
        private static extern uint StartTrace(out ulong handle, string name, IntPtr properties);
        [DllImport("advapi32.dll", EntryPoint = "ControlTraceW", CharSet = CharSet.Unicode)]
        private static extern uint ControlTrace(ulong handle, string name, IntPtr properties, uint control);
        public bool Supported {
            get {
                if (Environment.OSVersion.Platform != PlatformID.Win32NT || IntPtr.Size != 8) return false;
                var version = new VersionInfo { Size = (uint)Marshal.SizeOf(typeof(VersionInfo)) };
                return RtlGetVersion(ref version) == 0 && (version.Major > 6 || (version.Major == 6 && version.Minor >= 2));
            }
        }
        public static int PropertiesSize { get { return Marshal.SizeOf(typeof(Properties)); } }
        public static int WnodeSize { get { return Marshal.SizeOf(typeof(Wnode)); } }
        private static IntPtr Allocate(string name, Guid guid, bool start) {
            if (String.IsNullOrEmpty(name) || name.Length > 128 || name.IndexOf('\0') >= 0) throw new ArgumentException("Invalid owned trace name.");
            int size = PropertiesSize, bytes = size + (name.Length + 1) * 2 + 2;
            var properties = new Properties {
                Wnode = new Wnode { BufferSize = (uint)bytes, Guid = guid, ClientContext = 1, Flags = 0x00020000 },
                BufferSize = 64, MinimumBuffers = (uint)Math.Max(4, Environment.ProcessorCount * 2),
                MaximumBuffers = (uint)Math.Max(16, Environment.ProcessorCount * 4),
                LogFileMode = 0x02000000 | 0x00000100, FlushTimer = 2,
                // Process/thread identity events + physical disk completions and initiations.
                EnableFlags = start ? 0x00000001U | 0x00000002U | 0x00000100U | 0x00000400U | 0x10000000U : 0,
                LoggerNameOffset = (uint)size, LogFileNameOffset = 0
            };
            IntPtr memory = Marshal.AllocHGlobal(bytes);
            try {
                Marshal.Copy(new byte[bytes], 0, memory, bytes); Marshal.StructureToPtr(properties, memory, false);
                byte[] text = System.Text.Encoding.Unicode.GetBytes(name + "\0"); Marshal.Copy(text, 0, IntPtr.Add(memory, size), text.Length);
                return memory;
            } catch { Marshal.FreeHGlobal(memory); throw; }
        }
        public uint Start(string name, Guid sessionGuid, out ulong handle) {
            if (sessionGuid == Guid.Empty) throw new ArgumentException("Disk session GUID must be unique and nonempty.");
            IntPtr properties = Allocate(name, sessionGuid, true);
            try { return StartTrace(out handle, name, properties); } finally { Marshal.FreeHGlobal(properties); }
        }
        public uint Stop(ulong handle, string ownedName) {
            if (handle == 0) throw new ArgumentException("Cannot stop a trace without an owned handle.");
            IntPtr properties = Allocate(ownedName, Guid.Empty, false);
            try { return ControlTrace(handle, null, properties, 1); } finally { Marshal.FreeHGlobal(properties); }
        }
        public uint StopWithStatistics(ulong handle, string ownedName, out DiskTraceStatistics statistics) {
            if (handle == 0) throw new ArgumentException("Cannot seal a trace without an owned handle.");
            IntPtr properties = Allocate(ownedName, Guid.Empty, false);
            statistics = null;
            try {
                uint error = ControlTrace(handle, null, properties, 1);
                if (error == 0) {
                    var result = (Properties)Marshal.PtrToStructure(properties, typeof(Properties));
                    statistics = new DiskTraceStatistics(result.EventsLost, result.RealTimeBuffersLost, result.LogBuffersLost, result.BuffersWritten);
                }
                return error;
            } finally { Marshal.FreeHGlobal(properties); }
        }
        public uint Query(ulong handle, string ownedName, out DiskTraceStatistics statistics) {
            if (handle == 0) throw new ArgumentException("Cannot query a trace without an owned handle.");
            IntPtr properties = Allocate(ownedName, Guid.Empty, false);
            try {
                uint error = ControlTrace(handle, null, properties, 0); statistics = null;
                if (error == 0) {
                    var result = (Properties)Marshal.PtrToStructure(properties, typeof(Properties));
                    statistics = new DiskTraceStatistics(result.EventsLost, result.RealTimeBuffersLost, result.LogBuffersLost, result.BuffersWritten);
                }
                return error;
            } finally { Marshal.FreeHGlobal(properties); }
        }
        public uint FlushWithStatistics(ulong handle,string ownedName,out DiskTraceStatistics statistics) {
            if(handle==0)throw new ArgumentException("Cannot flush a trace without an owned handle.");
            IntPtr properties=Allocate(ownedName,Guid.Empty,false);statistics=null;
            try{
                uint error=ControlTrace(handle,null,properties,3);
                if(error==0){var result=(Properties)Marshal.PtrToStructure(properties,typeof(Properties));statistics=new DiskTraceStatistics(result.EventsLost,result.RealTimeBuffersLost,result.LogBuffersLost,result.BuffersWritten);}
                return error;
            }finally{Marshal.FreeHGlobal(properties);}
        }
    }
}
