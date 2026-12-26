using System;
using System.Collections.Generic;

namespace Ecc {
    // Immutable, payload-free result of one identity check. A nullable native
    // code is available only when the probe actually supplied a nonzero code;
    // neither a refusal nor success certifies trace transport or disk rates.
    public sealed class DiskIdentityVerification {
        public readonly bool Accepted;
        public readonly string Reason, Detail;
        public readonly uint? NativeError;
        internal DiskIdentityVerification(bool accepted, string reason, string detail, uint? error) {
            Accepted=accepted; Reason=reason; Detail=detail; NativeError=error;
        }
    }
    public sealed class DiskBufferProgress {
        public readonly long Callbacks,LastRecognizedEventQpc;
        public readonly uint BuffersRead;
        public readonly bool Failed;
        public bool ConsumerDeliveryCertified {get{return false;}}
        internal DiskBufferProgress(long callbacks,uint read,long last,bool failed){Callbacks=callbacks;BuffersRead=read;LastRecognizedEventQpc=last;Failed=failed;}
    }
    // Request-time identity only. PID zero means that profile exclusion cannot
    // be proven; completion-context PID/TID never supplies ownership.
    public sealed class UnresolvedDiskActivity {
        public readonly int Pid;
        public readonly long RequestQpc, CompletionQpc;
        public readonly string Reason;
        internal UnresolvedDiskActivity(int pid, long request, long completion, string reason) {
            Pid = pid; RequestQpc = request; CompletionQpc = completion; Reason = reason;
        }
    }
    public sealed class VerifiedDiskTransfer {
        public readonly int Pid, DiskNumber;
        public readonly long StartedUtc, RequestQpc, CompletionQpc;
        public readonly uint ThreadId, Bytes;
        public readonly ulong ProcessKey;
        public readonly bool Write;
        internal VerifiedDiskTransfer(int pid, long birth, ulong key, uint thread, int disk, uint bytes, bool write, long request, long completion) {
            Pid = pid; StartedUtc = birth; ProcessKey = key; ThreadId = thread;
            DiskNumber = disk; Bytes = bytes; Write = write; RequestQpc = request; CompletionQpc = completion;
        }
    }
    public sealed class DiskCorrelationSnapshot {
        public readonly bool Failed;
        public readonly string Failure;
        public readonly int Processes, Threads, Requests, Transfers;
        public readonly int PeakTransfers, TransfersAtFailure;
        public readonly long ResolvedCompletions, UnresolvedCompletions, LastEventQpc;
        internal DiskCorrelationSnapshot(bool failed, string failure, int processes, int threads, int requests, int transfers, long resolved, long unresolved, long last)
            : this(failed, failure, processes, threads, requests, transfers, resolved, unresolved, last, transfers, 0) { }
        internal DiskCorrelationSnapshot(bool failed, string failure, int processes, int threads, int requests, int transfers, long resolved, long unresolved, long last, int peak, int atFailure) {
            Failed = failed; Failure = failure; Processes = processes; Threads = threads;
            Requests = requests; Transfers = transfers; ResolvedCompletions = resolved; UnresolvedCompletions = unresolved; LastEventQpc = last;
            PeakTransfers = peak; TransfersAtFailure = atFailure;
        }
    }
    public sealed class DiskCorrelationBatch {
        public readonly DiskCorrelationSnapshot State;
        private readonly VerifiedDiskTransfer[] transfers;
        private readonly UnresolvedDiskActivity[] unresolved, pending;
        private readonly DecodedDiskTraceEvent[] processStarts;
        public DecodedDiskTraceEvent[] ProcessStarts { get { return (DecodedDiskTraceEvent[])processStarts.Clone(); } }
        public VerifiedDiskTransfer[] Transfers { get { return (VerifiedDiskTransfer[])transfers.Clone(); } }
        public UnresolvedDiskActivity[] Unresolved { get { return (UnresolvedDiskActivity[])unresolved.Clone(); } }
        public UnresolvedDiskActivity[] Pending { get { return (UnresolvedDiskActivity[])pending.Clone(); } }
        internal DiskCorrelationBatch(DiskCorrelationSnapshot state, VerifiedDiskTransfer[] values, UnresolvedDiskActivity[] unknown, UnresolvedDiskActivity[] unfinished, DecodedDiskTraceEvent[] starts) {
            State = state; transfers = values; unresolved = unknown; pending = unfinished;
            processStarts = starts;
        }
    }
    // Passive numeric correlation, not native identity verification or an interval
    // delivery certificate. A provider must verify PID+creation against the current
    // ETW process key before BindVerifiedProcess, and account for unresolved events
    // and all loss counters before publishing any rates. No paths/handles/threads.
    public sealed class DiskTraceCorrelation : IDiskTraceEventSink {
        private sealed class ProcessLifetime {
            internal uint Pid;
            internal ulong Key;
            internal long Since, Birth, VerifiedAt;
        }
        private sealed class ThreadLifetime {
            internal uint Pid;
            internal long Since;
            internal ProcessLifetime Process;
        }
        private sealed class Request {
            internal uint Thread;
            internal long Since, Birth;
            internal int Pid;
            internal ulong Key;
            internal bool Write;
        }
        private readonly object gate = new object();
        private readonly Dictionary<uint, ProcessLifetime> processes = new Dictionary<uint, ProcessLifetime>();
        private readonly Dictionary<uint, ThreadLifetime> threads = new Dictionary<uint, ThreadLifetime>();
        private readonly Dictionary<ulong, Request> requests = new Dictionary<ulong, Request>();
        private readonly Queue<VerifiedDiskTransfer> transfers = new Queue<VerifiedDiskTransfer>();
        private readonly List<UnresolvedDiskActivity> unresolvedActivities = new List<UnresolvedDiskActivity>();
        private readonly List<DecodedDiskTraceEvent> processStarts = new List<DecodedDiskTraceEvent>();
        private bool failed;
        private int peakTransfers, transfersAtFailure;
        private string failure = "";
        private DiskCapacitySnapshot capacitySnapshot;
        public DiskCapacitySnapshot GetCapacitySnapshot(){lock(gate){return capacitySnapshot;}}
        private long lastEvent, resolved, unresolved;
        private long bufferCallbacks;
        private uint lastBuffersRead;
        private readonly DiskTraceLossSlot bufferLoss=new DiskTraceLossSlot("correlation_buffer","buffer");
        public DiskTraceLossSnapshot[] GetLossSnapshot(){return new[]{bufferLoss.Snapshot()};}
        private long deliveredBoundary;
        private int readMode; // 1 finite drain, 2 delivered interval selection
        // Keep the equal-time refusal for issuer lifetime changes at either
        // endpoint. Completions depend on saved identities, never current owners.
        private const ulong ProcessTag = 1UL << 32;
        private Dictionary<ulong, bool> tickOwners = new Dictionary<ulong, bool>();
        private bool TrackOwner(ulong id, bool disk) {
            bool prior;
            if (tickOwners.TryGetValue(id, out prior)) {
                if (prior == disk) return true;
                Fail("Disk and lifetime events share a timestamp; cross-processor ownership order is uncertain.");
                return false;
            }
            if (tickOwners.Count == 65536) {
                Fail("Disk timestamp identity capacity exceeded.", "timestamp_ids", tickOwners.Count, 65536);
                return false;
            }
            tickOwners.Add(id, disk);
            return true;
        }
        public readonly int ProcessLimit, ThreadLimit, RequestLimit, TransferLimit;
        public DiskTraceCorrelation() : this(8192, 32768, 32768, 16384) { }
        public DiskTraceCorrelation(int processLimit, int threadLimit, int requestLimit, int transferLimit) {
            if (processLimit < 1 || processLimit > 8192 || threadLimit < 1 || threadLimit > 32768 || requestLimit < 1 || requestLimit > 32768 || transferLimit < 1 || transferLimit > 16384)
                throw new ArgumentException("Invalid disk correlation bounds.");
            ProcessLimit = processLimit; ThreadLimit = threadLimit; RequestLimit = requestLimit; TransferLimit = transferLimit;
        }
        public bool Failed { get { lock (gate) { return failed; } } }
        public bool HasVerifiedLifetimeAt(int pid, long startedUtc, long atQpc) {
            if (pid <= 0 || startedUtc <= 0 || atQpc < 0) return false;
            lock (gate) {
                ProcessLifetime process;
                return !failed && processes.TryGetValue((uint)pid, out process) && process.Key != 0 &&
                    process.Birth == startedUtc && process.Since <= atQpc && process.VerifiedAt <= atQpc;
            }
        }
        private void Fail(string reason,string category="other",int? occupancy=null,int? capacity=null) {
            // The reader callback owns this gate. Capture a scalar first-failure
            // receipt before releasing retained collections; no diagnostic sink
            // runs here and no failed receipt retains event/identity references.
            if(capacitySnapshot==null)capacitySnapshot=new DiskCapacitySnapshot("correlation",category,occupancy,capacity,
                processes.Count,threads.Count,requests.Count,transfers.Count,processStarts.Count,unresolvedActivities.Count,null,null,null,lastEvent);
            failed = true; failure = reason;
            tickOwners.Clear();
            transfersAtFailure = transfers.Count;
            processes.Clear(); threads.Clear(); requests.Clear(); transfers.Clear(); unresolvedActivities.Clear(); processStarts.Clear();
        }
        public void OnFailure(string reason) {
            lock (gate) { if (!failed) Fail(String.IsNullOrWhiteSpace(reason) ? "Disk correlation failed." : reason.Substring(0, Math.Min(reason.Length, 256))); }
        }
        public void OnBuffer(uint buffersRead, uint eventsLost, uint buffersLost) {
            lock(gate){
                if(failed)return;
                try{bufferLoss.Header(buffersRead,eventsLost,buffersLost);}catch{} // Preserve source facts before Fail clears retained correlation data.
                if(eventsLost!=0 || buffersLost!=0){Fail("Disk trace events/buffers were lost; correlation is incomplete.");return;}
                if(bufferCallbacks>0 && buffersRead<lastBuffersRead){Fail("Trace buffer count moved backwards; delivery observations are invalid.");return;}
                bufferCallbacks++;lastBuffersRead=buffersRead;
                // This callback observes delivery of a buffer, not all buffers
                // or a global timestamp boundary across processors.
            }
        }
        public DiskBufferProgress SnapshotBufferProgress(){lock(gate){return new DiskBufferProgress(bufferCallbacks,lastBuffersRead,lastEvent,failed);}}
        public bool BindVerifiedProcess(int pid, long startedUtc, ulong processKey, long observedQpc) {
            if (pid <= 0 || startedUtc <= 0 || processKey == 0 || observedQpc < 0) throw new ArgumentException("Invalid process verification facts.");
            lock (gate) {
                ProcessLifetime process;
                if (failed || !processes.TryGetValue((uint)pid, out process) || process.Key != processKey || observedQpc < process.Since || observedQpc < lastEvent) return false;
                if (process.Birth != 0 && process.Birth != startedUtc) { Fail("Creation identity changed for the same observed process lifetime."); return false; }
                if (process.Birth == 0) { process.Birth = startedUtc; process.VerifiedAt = observedQpc; }
                return true;
            }
        }
        // Verify creation against an opened, still-live Windows process object.
        // An unchanged ETW lifetime is a conditional association, not independent
        // kernel-pointer proof: sorted/loss-free native delivery is still required.
        public bool TryVerifyProcessCreation(int pid, long expectedStartedUtc, IDiskProcessProbe probe, out string detail) {
            DiskIdentityVerification result=ObserveProcessCreation(pid,expectedStartedUtc,probe);
            detail=result.Detail; return result.Accepted;
        }
        // The worker retains this fixed reason and available numeric error. Do
        // not infer codes from exception text, or log each synchronous probe.
        // Keep the same before/probe/after lifetime checks and acceptance guard
        // as the compatibility Boolean API above.
        public DiskIdentityVerification ObserveProcessCreation(int pid, long expectedStartedUtc, IDiskProcessProbe probe) {
            if (pid <= 0 || expectedStartedUtc <= 0 || probe == null) throw new ArgumentException("Invalid process verification request.");
            ProcessLifetime before;
            lock (gate) {
                if (failed || !processes.TryGetValue((uint)pid, out before)) return new DiskIdentityVerification(false,"trace_lifetime_missing","No usable trace process lifetime.",null);
            }
            DiskProcessObservation observation;
            try { observation = probe.Read(pid); }
            catch { return new DiskIdentityVerification(false,"probe_exception","Native process identity probe raised an exception.",null); }
            if (observation == null || !observation.Valid) return new DiskIdentityVerification(false,observation==null?"probe_no_result":"probe_unavailable",
                "Process creation unavailable ("+(observation==null?"no result":observation.Error.ToString())+").",observation==null || observation.Error==0 ? (uint?)null : observation.Error);
            if (observation.StartedUtc != expectedStartedUtc) return new DiskIdentityVerification(false,"creation_mismatch","Live process creation does not match profile ownership.",null);
            lock (gate) {
                ProcessLifetime after;
                if (failed || !processes.TryGetValue((uint)pid, out after) || !Object.ReferenceEquals(before, after)) {
                    return new DiskIdentityVerification(false,"trace_lifetime_changed","Trace process lifetime changed during identity verification.",null);
                }
                bool accepted = BindVerifiedProcess(pid, observation.StartedUtc, after.Key, observation.ObservedQpc);
                return new DiskIdentityVerification(accepted,accepted?"verified":"stale_or_conflicting",
                    accepted?"Creation verified; native delivery/key association still requires certification.":"Identity observation is stale or conflicting.",null);
            }
        }
        private bool RemoveThreads(uint pid) {
            var remove = new List<uint>();
            foreach (var pair in threads) if (pair.Value.Pid == pid) remove.Add(pair.Key);
            foreach (uint tid in remove) {
                // Preserve the link for an initiation delivered after removal.
                if (!TrackOwner(tid, false)) return false;
                threads.Remove(tid);
            }
            return true;
        }
        public void OnRecord(DiskTraceRecord record) {
            lock (gate) {
                if (failed) return;
                DecodedDiskTraceEvent value;
                try { value = DiskTraceDecoder.Decode(record); }
                catch (Exception error) { Fail(DiskTraceDecoder.DescribeFailure(record, error)); return; }
                if (value == null) return;
                if(readMode==2 && value.TimestampQpc<=deliveredBoundary){Fail("Disk event arrived behind a consumed interval boundary; delivery was incomplete.");return;}
                if (value.TimestampQpc < lastEvent) { Fail("Disk events arrived out of order; historical ownership is uncertain."); return; }
                if (value.TimestampQpc != lastEvent && tickOwners.Count != 0) {
                    // A large startup rundown must not leave a large bucket
                    // array to zero on every subsequent timestamp.
                    if (tickOwners.Count > 256) tickOwners = new Dictionary<ulong, bool>();
                    else tickOwners.Clear();
                }
                lastEvent = value.TimestampQpc;
                switch (value.Kind) {
                    case DiskTraceEventKind.ProcessStart:
                    case DiskTraceEventKind.ProcessRundownStart:
                        if (!TrackOwner(ProcessTag | value.ProcessId, false)) return;
                        if (value.Kind == DiskTraceEventKind.ProcessStart) {
                            if (processStarts.Count == ProcessLimit) { Fail("Disk process-start history capacity exceeded.","process_starts",processStarts.Count,ProcessLimit); return; }
                            processStarts.Add(value);
                        }
                        ProcessLifetime current;
                        if (processes.TryGetValue(value.ProcessId, out current)) {
                            if (value.Kind == DiskTraceEventKind.ProcessRundownStart && current.Key == value.ProcessKey) return; // Repeated rundown preserves verification.
                            if (!RemoveThreads(value.ProcessId)) return;
                        } else if (processes.Count == ProcessLimit) { Fail("Disk process correlation capacity exceeded.","processes",processes.Count,ProcessLimit); return; }
                        processes[value.ProcessId] = new ProcessLifetime { Pid = value.ProcessId, Key = value.ProcessKey, Since = value.TimestampQpc };
                        return;
                    case DiskTraceEventKind.ProcessEnd:
                    case DiskTraceEventKind.ProcessRundownEnd:
                        // End-rundown describes live processes at session end, not
                        // their exit. Actual end must agree with the tracked key.
                        if (value.Kind == DiskTraceEventKind.ProcessRundownEnd) return;
                        if (!TrackOwner(ProcessTag | value.ProcessId, false)) return;
                        if (processes.TryGetValue(value.ProcessId, out current)) {
                            if (current.Key != value.ProcessKey) { Fail("Process end disagreed with its lifetime key."); return; }
                            processes.Remove(value.ProcessId); RemoveThreads(value.ProcessId);
                        }
                        return;
                    case DiskTraceEventKind.ThreadStart:
                    case DiskTraceEventKind.ThreadRundownStart:
                        if (!TrackOwner(value.ThreadId, false)) return;
                        ThreadLifetime previous;
                        processes.TryGetValue(value.ProcessId, out current);
                        if (threads.TryGetValue(value.ThreadId, out previous)) {
                            if (value.Kind == DiskTraceEventKind.ThreadRundownStart && previous.Pid == value.ProcessId && Object.ReferenceEquals(previous.Process, current)) return;
                            // Preserve existing requests: their identity was saved
                            // at initiation, before this thread ID was reused.
                        } else if (threads.Count == ThreadLimit) { Fail("Disk thread correlation capacity exceeded.","threads",threads.Count,ThreadLimit); return; }
                        threads[value.ThreadId] = new ThreadLifetime { Pid = value.ProcessId, Since = value.TimestampQpc, Process = current };
                        return;
                    case DiskTraceEventKind.ThreadEnd:
                        if (!TrackOwner(value.ThreadId, false)) return;
                        if (threads.TryGetValue(value.ThreadId, out previous)) {
                            if (previous.Pid != value.ProcessId) { Fail("Thread end disagreed with its process."); return; }
                            threads.Remove(value.ThreadId);
                        }
                        return;
                    case DiskTraceEventKind.ThreadRundownEnd:
                        return; // Session-end rundown is not a thread exit.
                    case DiskTraceEventKind.ReadInit:
                    case DiskTraceEventKind.WriteInit:
                        if (!TrackOwner(value.ThreadId, true)) return;
                        if (threads.TryGetValue(value.ThreadId, out previous) && !TrackOwner(ProcessTag | previous.Pid, true)) return;
                        if (requests.ContainsKey(value.Irp)) { Fail("An IRP was reused before its completion; ownership is uncertain."); return; }
                        if (requests.Count == RequestLimit) { Fail("Disk request correlation capacity exceeded.","requests",requests.Count,RequestLimit); return; }
                        var request = new Request { Thread = value.ThreadId, Since = value.TimestampQpc, Write = value.Kind == DiskTraceEventKind.WriteInit };
                        if (previous != null && previous.Process != null && processes.TryGetValue(previous.Pid, out current)
                            && Object.ReferenceEquals(previous.Process, current)) {
                            request.Pid = (int)current.Pid; request.Key = current.Key;
                            if (current.Birth != 0 && value.TimestampQpc >= current.VerifiedAt) request.Birth = current.Birth;
                        }
                        requests.Add(value.Irp, request);
                        return;
                    case DiskTraceEventKind.ReadComplete:
                    case DiskTraceEventKind.WriteComplete:
                        if (value.HasIssuingThread && !TrackOwner(value.ThreadId, true)) return;
                        if (!requests.TryGetValue(value.Irp, out request)) { RecordUnresolved(0, 0, value.TimestampQpc, "Missing initiation"); return; }
                        if (!TrackOwner(request.Thread, true) || (request.Pid != 0 && !TrackOwner(ProcessTag | (uint)request.Pid, true))) return;
                        requests.Remove(value.Irp);
                        if (request.Write != (value.Kind == DiskTraceEventKind.WriteComplete)) {
                            Fail("Disk completion disagreed with its initiating request."); return;
                        }
                        if (!value.HasIssuingThread || request.Thread == 0 || request.Thread == UInt32.MaxValue) {
                            // Do not infer exclusion from the IRP alone or from
                            // completion-context headers. Keep this gap global.
                            RecordUnresolved(0, request.Since, value.TimestampQpc, "Disk issuing thread unavailable"); return;
                        }
                        if (request.Thread != value.ThreadId) { Fail("Disk completion disagreed with its initiating request."); return; }
                        if (request.Birth == 0) {
                            RecordUnresolved(request.Pid, request.Since, value.TimestampQpc,
                                request.Pid == 0 ? "Unknown request issuer" : "Process creation not verified"); return;
                        }
                        if (transfers.Count == TransferLimit) { Fail("Undrained disk transfer capacity exceeded.","transfers",transfers.Count,TransferLimit); return; }
                        transfers.Enqueue(new VerifiedDiskTransfer(request.Pid, request.Birth, request.Key, request.Thread, value.DiskNumber, value.TransferBytes, request.Write, request.Since, value.TimestampQpc));
                        if (transfers.Count > peakTransfers) peakTransfers = transfers.Count;
                        resolved++;
                        return;
                }
            }
        }
        public VerifiedDiskTransfer[] DrainTransfers() {
            return DrainBatch().Transfers;
        }
        private void RecordUnresolved(int pid, long request, long completion, string reason) {
            if (unresolvedActivities.Count == TransferLimit) { Fail("Unresolved disk activity capacity exceeded.","unresolved",unresolvedActivities.Count,TransferLimit); return; }
            unresolved++; unresolvedActivities.Add(new UnresolvedDiskActivity(pid, request, completion, reason));
        }
        public UnresolvedDiskActivity[] SnapshotUnresolved() {
            lock (gate) { return unresolvedActivities.ToArray(); }
        }
        public DiskCorrelationBatch SnapshotDeliveredBatch() {
            lock(gate){
                var pending=new List<UnresolvedDiskActivity>();
                foreach(var request in requests.Values)pending.Add(new UnresolvedDiskActivity(request.Pid,request.Since,0,"Pending initiation"));
                return new DiskCorrelationBatch(SnapshotLocked(),transfers.ToArray(),unresolvedActivities.ToArray(),pending.ToArray(),processStarts.ToArray());
            }
        }
        // Capture transfers and cumulative unresolved/failure counters together:
        // a reader callback cannot slip an unknown completion between these reads.
        public DiskCorrelationBatch DrainBatch() {
            lock (gate) {
                if(readMode==2)throw new InvalidOperationException("Cannot mix finite drains with delivered interval batches.");
                readMode=1;
                var pending = new List<UnresolvedDiskActivity>();
                foreach (var request in requests.Values)
                    pending.Add(new UnresolvedDiskActivity(request.Pid, request.Since, 0, "Pending initiation"));
                var result = new DiskCorrelationBatch(SnapshotLocked(), transfers.ToArray(), unresolvedActivities.ToArray(), pending.ToArray(), processStarts.ToArray());
                transfers.Clear(); processStarts.Clear(); return result;
            }
        }
        // Selects already-delivered facts only. This is NOT a native transport
        // checkpoint or permission to publish rates. The caller must establish
        // delivery/loss status independently before consuming a boundary.
        // Initiations remain owned until their eventual completion is resolved.
        // Verify the proposed end-of-window ownership under the same lock as
        // batch removal. A native callback cannot replace a lifetime between
        // the identity check and consumption. This is not a delivery certificate.
        public bool TryTakeDeliveredBatchThrough(long endQpc,DiskProfileOwnership[] ownership,out DiskCorrelationBatch batch) {
            var report = DiskTiming.Report;
            if (report == null) return TryTakeDeliveredBatchThroughCore(endQpc, ownership, out batch);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = TryTakeDeliveredBatchThroughCore(endQpc, ownership, out batch);
                failed = !value;
                return value;
            } finally { report("Sampler.DiskTraceCorrelation", started, failed); }
        }
        private bool TryTakeDeliveredBatchThroughCore(long endQpc,DiskProfileOwnership[] ownership,out DiskCorrelationBatch batch) {
            if(ownership==null)throw new ArgumentNullException("ownership");
            var snapshot=(DiskProfileOwnership[])ownership.Clone();
            foreach(var profile in snapshot)if(profile==null)throw new ArgumentException("Null disk profile ownership.");
            lock(gate){
                batch=null;
                if(failed)return false;
                foreach(var profile in snapshot)foreach(var identity in profile.Identities)
                    if(!HasVerifiedLifetimeAt(identity.Pid,identity.StartedUtc,endQpc))return false;
                batch=TakeDeliveredBatchThrough(endQpc);return true;
            }
        }
        public DiskCorrelationBatch TakeDeliveredBatchThrough(long endQpc) {
            lock(gate){
                if(readMode==1)throw new InvalidOperationException("Cannot mix delivered intervals with finite drains.");
                if(endQpc<=0 || endQpc<=deliveredBoundary)throw new ArgumentException("Interval boundaries must advance.");
                if(failed)throw new InvalidOperationException(failure);
                var values=new List<VerifiedDiskTransfer>();var future=new Queue<VerifiedDiskTransfer>();
                foreach(var transfer in transfers){if(transfer.CompletionQpc<=endQpc)values.Add(transfer);else future.Enqueue(transfer);}
                var unknown=new List<UnresolvedDiskActivity>();var remainingUnknown=new List<UnresolvedDiskActivity>();
                foreach(var activity in unresolvedActivities){if(activity.CompletionQpc<=endQpc)unknown.Add(activity);else remainingUnknown.Add(activity);}
                var starts=new List<DecodedDiskTraceEvent>();var futureStarts=new List<DecodedDiskTraceEvent>();
                foreach(var start in processStarts){if(start.TimestampQpc<=endQpc)starts.Add(start);else futureStarts.Add(start);}
                var pending=new List<UnresolvedDiskActivity>();
                foreach(var request in requests.Values)if(request.Since<=endQpc)pending.Add(new UnresolvedDiskActivity(request.Pid,request.Since,0,"Pending initiation"));
                var result=new DiskCorrelationBatch(SnapshotLocked(),values.ToArray(),unknown.ToArray(),pending.ToArray(),starts.ToArray());
                transfers.Clear();foreach(var transfer in future)transfers.Enqueue(transfer);
                unresolvedActivities.Clear();unresolvedActivities.AddRange(remainingUnknown);
                processStarts.Clear();processStarts.AddRange(futureStarts);
                readMode=2;deliveredBoundary=endQpc;return result;
            }
        }
        private DiskCorrelationSnapshot SnapshotLocked() {
            return new DiskCorrelationSnapshot(failed, failure, processes.Count, threads.Count, requests.Count, transfers.Count, resolved, unresolved, lastEvent, peakTransfers, transfersAtFailure);
        }
        public DiskCorrelationSnapshot Snapshot() {
            lock (gate) { return SnapshotLocked(); }
        }
    }
}
