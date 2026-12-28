using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace Ecc {
    public sealed class DiskTraceRecord {
        public readonly Guid Provider;
        public readonly byte Opcode, Version;
        public readonly uint ThreadId, ProcessId;
        public readonly long TimestampQpc;
        public readonly int PointerSize;
        private readonly byte[] payload;
        public byte[] Payload { get { return (byte[])payload.Clone(); } }
        public DiskTraceRecord(Guid provider, byte opcode, byte version, uint threadId, uint processId, long timestamp, int pointerSize, byte[] numericPayload) {
            if (numericPayload == null || numericPayload.Length > 56 || timestamp < 0 || (pointerSize != 4 && pointerSize != 8)) throw new ArgumentException("Invalid numeric trace record.");
            Provider = provider; Opcode = opcode; Version = version; ThreadId = threadId; ProcessId = processId; TimestampQpc = timestamp; PointerSize = pointerSize;
            payload = (byte[])numericPayload.Clone();
        }
    }
    public interface IDiskTraceEventSink {
        bool Failed { get; }
        void OnRecord(DiskTraceRecord record);
        void OnBuffer(uint buffersRead, uint headerEventsLost, uint headerBuffersLost);
        void OnFailure(string reason);
    }
    public interface IDiskTraceReaderApi : IDisposable {
        uint Open(string ownedSessionName, IDiskTraceEventSink sink, out ulong handle);
        uint Process(ulong handle);
        uint Close(ulong handle);
    }
    // Register this consumer with the session owner BEFORE TryOpenAndStart. Native
    // callbacks use managed C# only, never a PowerShell callback on a foreign thread.
    public sealed class DiskTraceConsumer : IDiskTraceConsumer, IDiskTraceNaturalConsumer, IDiskTraceEventSink {
        private static int progressPending;
        public static void RequestProgress() {
            if (Interlocked.CompareExchange(ref progressPending, 1, 0) != 0) return;
            try {
                new Thread(delegate() { Interlocked.Exchange(ref progressPending, 0); }) {
                    IsBackground = true, Name = "ECC disk delivery pulse"
                }.Start();
            } catch { Interlocked.Exchange(ref progressPending, 0); throw; }
        }
        private readonly object gate = new object();
        private readonly string name;
        private readonly IDiskTraceReaderApi api;
        private readonly IDiskTraceEventSink sink;
        private ulong handle;
        private Thread thread;
        private bool attempted, closeIssued, disposed;
        private volatile bool stopRequested, failed;
        private volatile bool expectedSessionEnd, naturalEndDelivered;
        private string failure = "";
        private readonly DiskTraceLossSlot headerLoss=new DiskTraceLossSlot("consumer_header","buffer");
        public DiskTraceLossSnapshot[] GetLossSnapshot(){return new[]{headerLoss.Snapshot()};}
        public DiskTraceConsumer(string ownedSessionName, IDiskTraceEventSink eventSink) : this(ownedSessionName, eventSink, new WindowsDiskTraceReaderApi()) { }
        public DiskTraceConsumer(string ownedSessionName, IDiskTraceEventSink eventSink, IDiskTraceReaderApi backend) {
            if (String.IsNullOrWhiteSpace(ownedSessionName) || !ownedSessionName.StartsWith("ECC-Disk-", StringComparison.Ordinal) || ownedSessionName.Length > 128 || ownedSessionName.IndexOf('\0') >= 0 || eventSink == null || backend == null)
                throw new ArgumentException("Invalid owned disk consumer.");
            name = ownedSessionName; sink = eventSink; api = backend;
        }
        public bool Failed { get { return failed; } }
        public string Failure { get { return failure; } }
        public bool IsAlive { get { lock (gate) { return thread != null && thread.IsAlive; } } }
        public bool OwnsHandle { get { lock (gate) { return handle != 0; } } }
        public bool TryGetOrderedBoundary(out long boundary) {
            boundary = 0;
            lock (gate) {
                var native = api as WindowsDiskTraceReaderApi;
                if (native == null || failed || stopRequested || disposed || thread == null || !thread.IsAlive || sink.Failed) return false;
                return native.TryGetOrderedBoundary(out boundary);
            }
        }
        public bool NaturalEndDelivered {
            get { try { return naturalEndDelivered && !failed && !sink.Failed; } catch { OnFailure("Disk sink completion state could not be read."); return false; } }
        }
        public void ExpectSessionEnd() {
            lock (gate) {
                if (disposed || stopRequested || failed || thread == null || !thread.IsAlive || handle == 0)
                    throw new InvalidOperationException("Reader cannot certify a natural session end in this state.");
                expectedSessionEnd = true;
            }
        }
        public bool TryOpenAndStart() {
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="failed";
            try {
                var result=TryOpenAndStartCore();
                if(result)outcome="completed";
                return result;
            } finally {
                try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("DiskTraceConsumer.cs","Start the disk trace reader to collect drive activity",
                        "The disk reader could not start for this session. Check capture permissions and restart drive monitoring with a fresh session.",started,outcome);
                } catch { }
            }
        }
        private bool TryOpenAndStartCore() {
            lock (gate) {
                if (attempted || disposed || stopRequested) throw new InvalidOperationException("Consumer can only start once before cleanup.");
                attempted = true; ulong opened;
                uint error;
                try { error = api.Open(name, this, out opened); }
                catch (Exception failure) { OnFailure("OpenTrace raised " + failure.GetType().Name + "."); throw; }
                if (error != 0) { OnFailure("OpenTrace unavailable (" + error + "): " + new Win32Exception((int)error).Message); return false; }
                if (opened == 0 || opened == UInt64.MaxValue) { OnFailure("OpenTrace returned an invalid handle."); throw new InvalidOperationException(Failure); }
                handle = opened;
                if (Failed) return false; // Compatibility failure still retains the opened handle for cleanup.
                // Both the OpenTrace handle and native reading thread are retained
                // before Thread.Start so partial construction can be drained/retried.
                thread = new Thread(Read) { IsBackground = true, Name = "ECC disk event reader" };
                try { thread.Start(); return true; }
                catch (Exception failure) { OnFailure("Disk reader startup raised " + failure.GetType().Name + "."); throw; }
            }
        }
        private void Read() {
            if (stopRequested) return;
            try {
                uint error = api.Process(handle);
                if (error != 0 && !(stopRequested && error == 1223)) OnFailure("ProcessTrace failed (" + error + ").");
                else if (!stopRequested) {
                    if (expectedSessionEnd && !failed && !sink.Failed) naturalEndDelivered = true;
                    else OnFailure("ProcessTrace ended before the consumer was stopped.");
                }
            } catch (Exception error) { OnFailure("ProcessTrace raised " + error.GetType().Name + "."); }
        }
        public void OnRecord(DiskTraceRecord record) {
            if (failed) return;
            try { if (!sink.Failed) sink.OnRecord(record); } catch (Exception error) { OnFailure("Disk event handler raised " + error.GetType().Name + "."); }
        }
        public void OnBuffer(uint buffersRead, uint headerEventsLost, uint headerBuffersLost) {
            if (failed) return;
            try{headerLoss.Header(buffersRead,headerEventsLost,headerBuffersLost);}catch{} // Passive numeric copy; never cross the native callback boundary.
            try {
                if (headerEventsLost != 0 || headerBuffersLost != 0) { OnFailure("Trace header reports lost disk/identity events."); return; }
                sink.OnBuffer(buffersRead, headerEventsLost, headerBuffersLost);
            } catch (Exception error) { OnFailure("Disk buffer handler raised " + error.GetType().Name + "."); }
        }
        public void OnFailure(string reason) {
            if (Interlocked.CompareExchange(ref failure, reason, "") != "") return;
            failed = true;
            try { sink.OnFailure(reason); } catch { } // No exception may cross a native callback boundary.
        }
        public void RequestStop() {
            lock (gate) {
                stopRequested = true;
                if (disposed || handle == 0 || closeIssued) return;
                uint error = api.Close(handle);
                // ERROR_CTX_CLOSE_PENDING is an accepted close request, not proof
                // that ProcessTrace and its callbacks have finished.
                if (error != 0 && error != 7007) throw new Win32Exception((int)error, "CloseTrace failed; consumer handle ownership retained.");
                closeIssued = true;
            }
        }
        public bool WaitForStop(int milliseconds) {
            if (milliseconds < 0 || milliseconds > 60000) throw new ArgumentException("Invalid trace drain wait.");
            Thread reader;
            lock (gate) { reader = thread; }
            // A published thread whose Start failed has no live worker to wait for.
            return reader == null || (reader.ThreadState & ThreadState.Unstarted) != 0 || reader.Join(milliseconds);
        }
        public void Dispose() {
            RequestStop();
            if (!WaitForStop(0)) throw new InvalidOperationException("Disk reader remains alive; callbacks and handle ownership retained.");
            lock (gate) {
                if (disposed) return;
                api.Dispose(); // Keep references intact if backend cleanup fails.
                handle = 0; thread = null; disposed = true;
            }
        }
    }
    public sealed class WindowsDiskTraceReaderApi : IDiskTraceReaderApi {
        public static readonly Guid DiskProvider = new Guid("3d6fa8d4-fe05-11d0-9dda-00c04fd7ba7c");
        public static readonly Guid ThreadProvider = new Guid("3d6fa8d1-fe05-11d0-9dda-00c04fd7ba7c");
        public static readonly Guid ProcessProvider = new Guid("3d6fa8d0-fe05-11d0-9dda-00c04fd7ba7c");
        [StructLayout(LayoutKind.Sequential)] private struct Descriptor { public ushort Id; public byte Version, Channel, Level, Opcode; public ushort Task; public ulong Keyword; }
        [StructLayout(LayoutKind.Sequential)] private struct Header {
            public ushort Size, Type, Flags, Property;
            public uint Thread, Process; public long Timestamp; public Guid Provider;
            public Descriptor Descriptor; public uint KernelTime, UserTime; public Guid Activity;
        }
        [StructLayout(LayoutKind.Sequential)] private struct Record {
            public Header Header; public uint BufferContext; public ushort ExtendedCount, Length;
            public IntPtr ExtendedData, UserData, UserContext;
        }
        [StructLayout(LayoutKind.Sequential)] private struct LegacyHeader {
            public ushort Size, Flags; public byte Type, Level; public ushort Version;
            public uint Thread, Process; public long Timestamp; public Guid Provider; public uint KernelTime, UserTime;
        }
        [StructLayout(LayoutKind.Sequential)] private struct LegacyEvent {
            public LegacyHeader Header; public uint Instance, ParentInstance; public Guid ParentGuid;
            public IntPtr MofData; public uint MofLength, BufferContext;
        }
        [StructLayout(LayoutKind.Sequential)] private struct SystemTime { public ushort Year, Month, Weekday, Day, Hour, Minute, Second, Millisecond; }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] private struct TimeZone {
            public int Bias; [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string StandardName;
            public SystemTime StandardDate; public int StandardBias;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string DaylightName;
            public SystemTime DaylightDate; public int DaylightBias;
        }
        [StructLayout(LayoutKind.Sequential)] private struct LogHeader {
            public uint BufferSize, Version, ProviderVersion, Processors; public long EndTime;
            public uint TimerResolution, MaximumFileSize, LogFileMode, BuffersWritten, StartBuffers, PointerSize, EventsLost, CpuSpeed;
            public IntPtr LoggerName, FileName; public TimeZone TimeZone;
            public long BootTime, PerfFrequency, StartTime; public uint ReservedFlags, BuffersLost;
        }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] private struct Logfile {
            [MarshalAs(UnmanagedType.LPWStr)] public string FileName;
            [MarshalAs(UnmanagedType.LPWStr)] public string LoggerName;
            public long CurrentTime; public uint BuffersRead, Mode; public LegacyEvent CurrentEvent; public LogHeader Header;
            public IntPtr BufferCallback; public uint BufferSize, Filled, EventsLost; public IntPtr EventCallback;
            public uint IsKernelTrace; public IntPtr Context;
        }
        [UnmanagedFunctionPointer(CallingConvention.Winapi)] private delegate void EventCallback(IntPtr record);
        [UnmanagedFunctionPointer(CallingConvention.Winapi)] private delegate uint BufferCallback(IntPtr logfile);
        [DllImport("advapi32.dll", EntryPoint = "OpenTraceW", CharSet = CharSet.Unicode, SetLastError = true)] private static extern ulong OpenTrace(ref Logfile logfile);
        [DllImport("advapi32.dll")] private static extern uint ProcessTrace([In] ulong[] handles, uint count, IntPtr start, IntPtr end);
        [DllImport("advapi32.dll")] private static extern uint CloseTrace(ulong handle);
        private IDiskTraceEventSink sink;
        private EventCallback eventCallback;
        private BufferCallback bufferCallback;
        private ulong opened;
        private volatile bool processing, closing, callbackFailed;
        private long orderedEventQpc;
        internal bool TryGetOrderedBoundary(out long boundary) {
            // ProcessTrace orders QPC events by timestamp. Exclude the entire
            // newest timestamp because equal timestamps on different CPUs can
            // be delivered in either order. Flush/callback counts are NOT proof.
            boundary = Interlocked.Read(ref orderedEventQpc) - 1;
            return processing && !closing && !callbackFailed && boundary > 1;
        }
        public static int RecordSize { get { return Marshal.SizeOf(typeof(Record)); } }
        public static int HeaderSize { get { return Marshal.SizeOf(typeof(Header)); } }
        public static int LogfileSize { get { return Marshal.SizeOf(typeof(Logfile)); } }
        private void Fail(string reason) { callbackFailed = true; try { if (sink != null) sink.OnFailure(reason); } catch { } }
        public static DiskTraceRecord CopyRecord(IntPtr address) {
            if (address == IntPtr.Zero || IntPtr.Size != 8) throw new ArgumentException("Unsupported/null native trace record.");
            var record = (Record)Marshal.PtrToStructure(address, typeof(Record)); var header = record.Header;
            // System-logger metadata and unrelated providers are not disk or
            // lifetime input. Their headers must not invalidate our accounting.
            if (header.Provider != DiskProvider && header.Provider != ThreadProvider && header.Provider != ProcessProvider) return null;
            // ProcessTrace normalizes classic kernel records into EVENT_RECORD.
            // Their Size describes the original logged record (e.g. 44 bytes
            // for the server's 12-byte WriteInit), not this 80-byte managed
            // EVENT_HEADER layout. UserDataLength below bounds payload copying.
            bool classic = (header.Flags & 0x100) != 0;
            if (header.Size == 0 || (!classic && header.Size < HeaderSize) || header.Timestamp < 0)
                throw new InvalidDataException("Invalid trace event header.");
            int pointerSize = (header.Flags & 0x20) != 0 ? 4 : 8;
            if ((header.Flags & 0x60) == 0x60) throw new InvalidDataException("Conflicting trace pointer-size flags.");
            int length = DiskTraceDecoder.NumericPrefixLength(header.Provider, header.Descriptor.Opcode, header.Descriptor.Version, pointerSize);
            if (length == 0) return null;
            if (record.Length < length || record.UserData == IntPtr.Zero) throw new InvalidDataException("Truncated disk/identity event.");
            var bytes = new byte[length]; Marshal.Copy(record.UserData, bytes, 0, length);
            return new DiskTraceRecord(header.Provider, header.Descriptor.Opcode, header.Descriptor.Version, header.Thread, header.Process, header.Timestamp, pointerSize, bytes);
        }
        public static string DescribeRecordFailure(IntPtr address, Exception error) {
            // Numeric schema facts only: no payload, SID, path, command line or
            // kernel/UserData addresses. Retain the first useful rejection reason.
            string metadata = "unreadable event metadata";
            if (address != IntPtr.Zero) {
                try {
                    var record = (Record)Marshal.PtrToStructure(address, typeof(Record)); var header = record.Header;
                    metadata = "provider=" + header.Provider + " op=" + header.Descriptor.Opcode + " ver=" + header.Descriptor.Version +
                        " bits=" + ((header.Flags & 0x20) != 0 ? 32 : 64) + " len=" + record.Length +
                        " header=" + header.Size + " flags=0x" + header.Flags.ToString("X");
                } catch { }
            }
            string reason = error == null ? "unknown rejection" : error.GetType().Name + ": " + error.Message;
            return "Trace record rejected [" + metadata + "]: " + reason.Substring(0, Math.Min(reason.Length, 160));
        }
        public uint Open(string ownedSessionName, IDiskTraceEventSink eventSink, out ulong handle) {
            handle = 0;
            if (IntPtr.Size != 8 || Environment.OSVersion.Platform != PlatformID.Win32NT) return 50;
            if (opened != 0 || sink != null) throw new InvalidOperationException("Reader backend cannot be opened twice.");
            if (eventSink == null || String.IsNullOrWhiteSpace(ownedSessionName) || !ownedSessionName.StartsWith("ECC-Disk-", StringComparison.Ordinal) || ownedSessionName.Length > 128 || ownedSessionName.IndexOf('\0') >= 0) throw new ArgumentException("Invalid owned trace reader.");
            sink = eventSink;
            eventCallback = delegate(IntPtr record) {
                if (callbackFailed) return;
                try {
                    if (sink.Failed) return;
                    var value = CopyRecord(record);
                    if (value != null) {
                        long previous = Interlocked.Read(ref orderedEventQpc);
                        if (value.TimestampQpc <= 0 || value.TimestampQpc < previous || value.TimestampQpc > System.Diagnostics.Stopwatch.GetTimestamp())
                            throw new InvalidDataException("Native QPC delivery order is invalid.");
                        sink.OnRecord(value);
                        // Publish only after the sink has processed this callback.
                        if (!sink.Failed) Interlocked.Exchange(ref orderedEventQpc, value.TimestampQpc);
                    }
                }
                catch (Exception error) { Fail(DescribeRecordFailure(record, error)); }
            };
            bufferCallback = delegate(IntPtr pointer) {
                if (callbackFailed) return 0;
                try {
                    if (sink.Failed) return 0;
                    var logfile = (Logfile)Marshal.PtrToStructure(pointer, typeof(Logfile));
                    // Logfile.EventsLost is documented as unused. Session queries and
                    // Logfile.Header loss counters are separate required loss sources.
                    sink.OnBuffer(logfile.BuffersRead, logfile.Header.EventsLost, logfile.Header.BuffersLost);
                    return callbackFailed || sink.Failed ? 0U : 1U;
                } catch (Exception error) { Fail("Trace buffer callback raised " + error.GetType().Name + "."); return 0; }
            };
            var input = new Logfile { LoggerName = ownedSessionName, Mode = 0x10000000 | 0x00000100 | 0x00001000,
                EventCallback = Marshal.GetFunctionPointerForDelegate(eventCallback), BufferCallback = Marshal.GetFunctionPointerForDelegate(bufferCallback) };
            ulong result = OpenTrace(ref input);
            if (result == UInt64.MaxValue) {
                uint error = (uint)Marshal.GetLastWin32Error(); ClearCallbacks(); return error == 0 ? 6U : error;
            }
            opened = handle = result;
            if (input.Header.PerfFrequency != System.Diagnostics.Stopwatch.Frequency) {
                Fail("Trace QPC frequency differs from the sampler clock.");
                // The returned OpenTrace handle still belongs to the consumer. It
                // must be attached/closed even when compatibility validation fails.
            }
            return 0;
        }
        public uint Process(ulong handle) {
            if (handle == 0 || handle != opened) throw new InvalidOperationException("Invalid consumer trace handle.");
            if (closing) return 1223;
            processing = true;
            try { uint error = ProcessTrace(new ulong[] { handle }, 1, IntPtr.Zero, IntPtr.Zero); return closing && (error == 6 || error == 87) ? 1223U : error; }
            finally { processing = false; }
        }
        public uint Close(ulong handle) {
            if (handle == 0 || handle != opened) throw new InvalidOperationException("Cannot close an unowned reader handle.");
            uint error = CloseTrace(handle);
            if (error == 0 || error == 7007) closing = true;
            return error;
        }
        private void ClearCallbacks() { sink = null; eventCallback = null; bufferCallback = null; }
        public void Dispose() {
            if (processing || (opened != 0 && !closing)) throw new InvalidOperationException("Native reader handle/callbacks remain active.");
            ClearCallbacks(); opened = 0;
        }
    }
}
