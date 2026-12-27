using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using Ecc;

// Standalone, bounded native acceptance harness. Never imported by ECC.
public static class DiskCaptureFixture {
    // One entry per finite phase, never per I/O, buffer, poll or writer block.
    public sealed class PhaseTiming {
        public string Phase;
        public DateTime StartedUtc, EndedUtc;
        public double StartedElapsedMs, EndedElapsedMs, ExecutionMs;
        public int CallerThreadId;
    }
    public sealed class Result {
        public bool Passed, WriterHarnessPassed, NativeAttempted, SessionStarted;
        public bool TransportDrained, CaptureVerified, AttributionComplete, ResourcesReleased, ProfileWindowCertified;
        public uint StartError;
        public string Detail;
        public long UnresolvedCompletions, WriterOneWriteBytes, WriterTwoWriteBytes;
        public long MissingInitiationCompletions, UnverifiedProcessCompletions, UnknownIssuerCompletions, ResolvedCompletions;
        public int PendingRequests;
        public int WritersStarted, VerifiedWriters;
        public int WriterChecks;
        public string CaptureId=Guid.NewGuid().ToString("N"), Phase="prepared", PhaseBeforeCleanup, CaptureOutcome="unknown", Outcome="unknown";
        public string OriginalErrorKind="none", CleanupErrorKind="none", FirstTraceCleanupErrorKind="none";
        public bool CleanupAttempted, CleanupReturned, CleanupFailed, LossObservationFailed;
        public bool? SessionRetained, ConsumerRetained, ReaderAlive, ReaderHandleRetained;
        public int TraceCleanupAttempts, TraceCleanupFailedAttempts;
        public DateTime StartedAtUtc, EndedAtUtc;
        public double? ExecutionMs, CleanupMs, TotalMs;
        public readonly System.Collections.Generic.List<PhaseTiming> PhaseTimings=new System.Collections.Generic.List<PhaseTiming>();
        public object[] BeforeCleanupLoss=new object[0], AfterCleanupLoss=new object[0];
        public object[] BeforeCleanupCapacity=new object[0], AfterCleanupCapacity=new object[0];
    }
    private sealed class Writer : IDisposable {
        internal readonly EventWaitHandle Ready, Release;
        internal readonly string Path;
        internal Process Process;
        internal long Birth;
        private bool started;
        internal Writer(string directory, int index) : this(directory, index, false) { }
        internal Writer(string directory, int index, bool shortOutput) {
            string token = "ECC-DiskFixture-" + Guid.NewGuid().ToString("N");
            Path = System.IO.Path.Combine(directory, "writer-" + index + "-" + token + ".bin");
            Ready = new EventWaitHandle(false, EventResetMode.ManualReset, token + "-ready");
            try {
                Release = new EventWaitHandle(false, EventResetMode.ManualReset, token + "-release");
                var info = new ProcessStartInfo(Assembly.GetExecutingAssembly().Location,
                    "writer \"" + Path + "\" " + token + (shortOutput ? " short" : ""));
                info.UseShellExecute = false; info.CreateNoWindow = true;
                Process = new Process(); Process.StartInfo = info;
                if (!Process.Start()) throw new Exception("Writer did not start");
                started = true;
                if (!Ready.WaitOne(5000)) throw new Exception("Writer readiness timed out");
                Birth = Process.StartTime.ToUniversalTime().Ticks; Birth -= Birth % 10;
                if (File.Exists(Path)) throw new Exception("Writer wrote before release");
            } catch { Dispose(); throw; }
        }
        internal void Wait() {
            if (!Process.WaitForExit(15000)) throw new Exception("Owned writer completion timed out");
            if (Process.ExitCode != 0) throw new Exception("Owned writer failed: " + Process.ExitCode);
            if (!File.Exists(Path) || new FileInfo(Path).Length != 8 * 1024 * 1024)
                throw new Exception("Writer output length incorrect");
        }
        public void Dispose() {
            // Kill only the retained Process object created by this harness, never a discovered PID.
            try {
                if (Process != null) {
                    if (started && !Process.HasExited) { Process.Kill(); if (!Process.WaitForExit(5000)) throw new Exception("Owned writer did not exit"); }
                    Process.Dispose(); Process = null;
                }
            } finally {
                try { if (Release != null) Release.Dispose(); }
                finally { Ready.Dispose(); if (File.Exists(Path)) File.Delete(Path); }
            }
        }
    }
    public static int Main(string[] args) {
        if ((args.Length != 3 && args.Length != 4) || args[0] != "writer") return 2;
        try {
            using (var ready = EventWaitHandle.OpenExisting(args[2] + "-ready"))
            using (var release = EventWaitHandle.OpenExisting(args[2] + "-release")) {
                ready.Set(); if (!release.WaitOne(20000)) return 3;
                byte[] block = new byte[65536]; new Random(417).NextBytes(block);
                using (var file = new FileStream(args[1], FileMode.CreateNew, FileAccess.Write,
                    FileShare.None, block.Length, FileOptions.WriteThrough)) {
                    for (int i = 0; i < (args.Length == 4 ? 1 : 128); i++) file.Write(block, 0, block.Length);
                    file.Flush(true);
                }
            }
            return 0;
        } catch { return 4; }
    }
    private static int WriterSelfTest(string directory) {
        int checks = 0;
        Writer first = null, second = null;
        string firstPath = null, secondPath = null;
        try {
            first = new Writer(directory, 1); second = new Writer(directory, 2);
            firstPath = first.Path; secondPath = second.Path;
            if (first.Process.Id == second.Process.Id || first.Birth <= 0 || second.Birth <= 0)
                throw new Exception("Writer identities invalid");
            checks += 3; // Both gates held without files, distinct live identities.
            first.Release.Set(); second.Release.Set(); first.Wait(); second.Wait();
            checks += 4; // Successful exit and exact output length for each writer.
        } finally { try { if (second != null) second.Dispose(); } finally { if (first != null) first.Dispose(); } }
        if (File.Exists(firstPath) || File.Exists(secondPath)) throw new Exception("Completed writer files retained");
        checks++;
        var blocked = new Writer(directory, 3);
        using (var retained = Process.GetProcessById(blocked.Process.Id)) {
            string path = blocked.Path;
            blocked.Dispose();
            if (!retained.WaitForExit(5000) || File.Exists(path)) throw new Exception("Blocked helper retained");
            checks++;
        }
        using (var shortWriter = new Writer(directory, 4, true)) {
            shortWriter.Release.Set(); bool rejected = false;
            try { shortWriter.Wait(); } catch (Exception error) { rejected = error.Message == "Writer output length incorrect"; }
            if (!rejected) throw new Exception("Incomplete output was accepted");
            checks++;
        }
        return checks;
    }
    static string ErrorKind(Exception error) {
        if(error is OperationCanceledException)return "cancelled";
        if(error is System.ComponentModel.Win32Exception)return "native";
        if(error is IOException)return "io";
        if(error is InvalidOperationException)return "invalid_operation";
        return "other";
    }
    static object[] CopyLoss(Result result,DiskTraceSession owner,DiskTraceConsumer consumer,DiskTraceCorrelation sink) {
        var values=new System.Collections.Generic.List<object>();
        try{if(owner!=null)foreach(var item in owner.GetLossSnapshot())values.Add(item.ToMetadata());}catch{result.LossObservationFailed=true;}
        try{if(consumer!=null)foreach(var item in consumer.GetLossSnapshot())values.Add(item.ToMetadata());}catch{result.LossObservationFailed=true;}
        try{if(sink!=null)foreach(var item in sink.GetLossSnapshot())values.Add(item.ToMetadata());}catch{result.LossObservationFailed=true;}
        return values.ToArray();
    }
    static void EndPhase(Result result,Stopwatch total) {
        if(result.PhaseTimings.Count==0)return;
        var phase=result.PhaseTimings[result.PhaseTimings.Count-1];
        phase.EndedUtc=DateTime.UtcNow;phase.EndedElapsedMs=total.Elapsed.TotalMilliseconds;
        phase.ExecutionMs=phase.EndedElapsedMs-phase.StartedElapsedMs;
    }
    static void BeginPhase(Result result,Stopwatch total,string phase) {
        EndPhase(result,total);result.Phase=phase;
        result.PhaseTimings.Add(new PhaseTiming{Phase=phase,StartedUtc=DateTime.UtcNow,
            StartedElapsedMs=total.Elapsed.TotalMilliseconds,CallerThreadId=Thread.CurrentThread.ManagedThreadId});
    }
    static object[] CopyCapacity(Result result,DiskTraceCorrelation sink,ProfileDiskCapture capture) {
        var values=new System.Collections.Generic.List<object>();
        try{if(sink!=null){var snapshot=sink.GetCapacitySnapshot();if(snapshot!=null)values.Add(snapshot.ToMetadata());}}catch{result.LossObservationFailed=true;}
        try{if(capture!=null){var snapshot=capture.GetCapacitySnapshot();if(snapshot!=null)values.Add(snapshot.ToMetadata());}}catch{result.LossObservationFailed=true;}
        return values.ToArray();
    }
    public static Result Run(string directory) { return Run(directory,new Result()); }
    // The synchronous caller retains this result before acquisition. Even when
    // Run throws, it receives copied source facts and independent cleanup status.
    // No Process, exception or native owner reference enters the report model.
    public static Result Run(string directory,Result result) {
        if(result==null)throw new ArgumentNullException("result");
        result.StartedAtUtc=DateTime.UtcNow;var total=Stopwatch.StartNew();
        DiskTraceSession owner=null;DiskTraceConsumer consumer=null;DiskTraceCorrelation sink=null;
        Writer first=null,second=null;Exception primary=null;ProfileDiskCapture profileCapture=null;
        try {
            BeginPhase(result,total,"writer_self_test");
            result.WriterChecks = WriterSelfTest(directory); result.WriterHarnessPassed = true;
            owner = new DiskTraceSession();

            BeginPhase(result,total,"session_start");result.NativeAttempted = true;
            if (!owner.TryStart()) {
                result.StartError = owner.LastError; result.Detail = owner.Detail;
                // Refusal contract passes, but never counts as native acceptance.
                result.Passed = owner.State == DiskTraceState.Unavailable && !owner.OwnsSession;
                return result;
            }
            result.SessionStarted = true;
            BeginPhase(result,total,"reader_open");sink = new DiskTraceCorrelation();
            consumer = new DiskTraceConsumer(owner.Name, sink);
            owner.AttachConsumer(consumer);
            if (!consumer.TryOpenAndStart()) throw new Exception("Reader unavailable: " + consumer.Failure);
            BeginPhase(result,total,"writer_start");first = new Writer(directory, 1); result.WritersStarted++;
            second = new Writer(directory, 2); result.WritersStarted++;
            BeginPhase(result,total,"identity_verification");bool firstVerified = false, secondVerified = false;
            var probe = new WindowsDiskProcessProbe(); string detail = "No process event delivered";
            var clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 10000 && !sink.Failed && !consumer.Failed) {
                if (!firstVerified) firstVerified = sink.TryVerifyProcessCreation(first.Process.Id, first.Birth, probe, out detail);
                if (!secondVerified) secondVerified = sink.TryVerifyProcessCreation(second.Process.Id, second.Birth, probe, out detail);
                if (firstVerified && secondVerified) break;
                Thread.Sleep(20);
            }
            result.VerifiedWriters = (firstVerified ? 1 : 0) + (secondVerified ? 1 : 0);
            if (result.VerifiedWriters != 2) {
                result.Detail = "Writer identities unavailable: " + (sink.Failed ? sink.Snapshot().Failure : detail);
                return result;
            }
            int firstPid = first.Process.Id, secondPid = second.Process.Id;
            var ownership = new[] {
                new DiskProfileOwnership("WriterOne", "one", new[] { new DiskProcessIdentity(firstPid, first.Birth) }),
                new DiskProfileOwnership("WriterTwo", "two", new[] { new DiskProcessIdentity(secondPid, second.Birth) })
            };
            profileCapture = new ProfileDiskCapture(owner, sink, ownership, Stopwatch.GetTimestamp());
            BeginPhase(result,total,"measurement");first.Release.Set(); second.Release.Set(); first.Wait(); second.Wait();
            BeginPhase(result,total,"finite_seal");clock.Restart();
            while (clock.ElapsedMilliseconds < 15000 && !result.TransportDrained)
                result.TransportDrained = owner.TryDrainTransport(500);
            BeginPhase(result,total,"attribution");var state = sink.Snapshot();
            result.UnresolvedCompletions = state.UnresolvedCompletions;
            result.ResolvedCompletions = state.ResolvedCompletions; result.PendingRequests = state.Requests;
            foreach (var activity in sink.SnapshotUnresolved()) {
                if (activity.Reason == "Missing initiation") result.MissingInitiationCompletions++;
                else if (activity.Reason == "Unknown request issuer" || activity.Reason == "Disk issuing thread unavailable") result.UnknownIssuerCompletions++;
                else result.UnverifiedProcessCompletions++;
            }
            var window = profileCapture.Complete(ownership);
            result.ProfileWindowCertified = window.Certified;
            foreach (var frame in window.Frames) foreach (var disk in frame.Disks) {
                if (frame.Prefix == "WriterOne") result.WriterOneWriteBytes += (long)disk.WriteBytes;
                if (frame.Prefix == "WriterTwo") result.WriterTwoWriteBytes += (long)disk.WriteBytes;
            }
            result.AttributionComplete = !state.Failed && window.Certified;
            // File length does not equal physical bytes (cache/writeback). Require observed identity-bound writes.
            result.CaptureVerified = result.TransportDrained && result.AttributionComplete && result.ProfileWindowCertified &&
                result.WriterOneWriteBytes > 0 && result.WriterTwoWriteBytes > 0;
            result.Passed = result.CaptureVerified;
            result.Detail = state.Failed ? state.Failure : result.CaptureVerified ?
                "Finite controlled capture accepted; ongoing live intervals still unverified" :
                "Finite capture incomplete: " + window.Detail;
            return result;
        } catch(Exception error) {
            primary=error;result.Passed=false;result.OriginalErrorKind=ErrorKind(error);throw;
        } finally {
            EndPhase(result,total);result.ExecutionMs=total.Elapsed.TotalMilliseconds;result.PhaseBeforeCleanup=result.Phase;
            result.CaptureOutcome=primary!=null?(result.OriginalErrorKind=="cancelled"?"cancelled":"failed"):!result.SessionStarted?"refused":result.CaptureVerified?"verified_finite":"incomplete";
            result.BeforeCleanupLoss=CopyLoss(result,owner,consumer,sink);
            result.BeforeCleanupCapacity=CopyCapacity(result,sink,profileCapture);
            // These flags cover the trace and measured writer locals. Inner
            // writer-self-test cleanup has its own existing checks and limits.
            BeginPhase(result,total,"cleanup");result.CleanupAttempted=owner!=null || first!=null || second!=null;var cleanupClock=Stopwatch.StartNew();
            Exception cleanup=null;
            // Retain the existing bounded trace retry policy. Writer cleanup
            // attempts are independent; one failure cannot skip another owner.
            if(owner!=null){
                Exception traceCleanup=null;var clock=Stopwatch.StartNew();
                do {
                    result.TraceCleanupAttempts++;
                    try { owner.Dispose(); traceCleanup=null; break; }
                    catch(Exception error){traceCleanup=error;result.TraceCleanupFailedAttempts++;if(result.FirstTraceCleanupErrorKind=="none")result.FirstTraceCleanupErrorKind=ErrorKind(error);Thread.Sleep(20);}
                }while(clock.ElapsedMilliseconds < 5000);
                if(traceCleanup!=null)cleanup=traceCleanup;
            }
            try{if(second!=null)second.Dispose();}catch(Exception error){if(cleanup==null)cleanup=error;}
            try{if(first!=null)first.Dispose();}catch(Exception error){if(cleanup==null)cleanup=error;}
            result.AfterCleanupLoss=CopyLoss(result,owner,consumer,sink);
            result.AfterCleanupCapacity=CopyCapacity(result,sink,profileCapture);
            if(owner!=null){
                try{result.SessionRetained=owner.OwnsSession;result.ConsumerRetained=owner.OwnsConsumer;
                    result.ReaderAlive=consumer!=null?consumer.IsAlive:false;result.ReaderHandleRetained=consumer!=null?consumer.OwnsHandle:false;
                }catch{result.LossObservationFailed=true;} // Unknown is not release.
            }
            result.CleanupFailed=cleanup!=null;result.CleanupReturned=result.CleanupAttempted && cleanup==null;
            result.ResourcesReleased=owner!=null && cleanup==null && result.SessionRetained==false && result.ConsumerRetained==false && result.ReaderAlive==false && result.ReaderHandleRetained==false;
            result.CleanupErrorKind=cleanup==null?"none":ErrorKind(cleanup);
            EndPhase(result,total);result.CleanupMs=cleanupClock.Elapsed.TotalMilliseconds;result.TotalMs=total.Elapsed.TotalMilliseconds;result.EndedAtUtc=DateTime.UtcNow;
            result.Outcome=cleanup!=null?(primary!=null?"failed_with_cleanup":"cleanup_failed"):result.CaptureOutcome;result.Phase="ended";
            if(cleanup!=null){result.Passed=false;if(primary==null)System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(cleanup).Throw();}
            // When primary is non-null the original throw continues unchanged.
        }
    }
}
