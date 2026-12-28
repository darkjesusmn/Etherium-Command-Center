using System;
using System.Collections.Generic;

namespace Ecc {
    // One detached first-failure receipt per passive owner. Only reviewed fixed
    // categories and numeric occupancies survive clearing; no payload, identity,
    // address, owner reference or growing history. Unknown is distinct from zero.
    // Caller holds its existing correlation/ledger gate; observation timing is
    // inclusive local bookkeeping, not queue wait or exclusive kernel execution.
    public sealed class DiskCapacitySnapshot {
        public readonly string Source, Category;
        public readonly int? Occupancy, Capacity;
        public readonly int? Processes, Threads, Requests, Transfers, ProcessStarts, Unresolved, Pending, Profiles, Owners;
        public readonly long? EventQpc;
        public readonly DateTime StartedAtUtc, EndedAtUtc;
        public readonly double ObservationMs;
        public readonly int CallingManagedThreadId;
        internal DiskCapacitySnapshot(string source,string category,int? occupancy,int? capacity,
            int? processes,int? threads,int? requests,int? transfers,int? starts,int? unresolved,int? pending,int? profiles,int? owners,long? eventQpc) {
            StartedAtUtc=DateTime.UtcNow;long at=System.Diagnostics.Stopwatch.GetTimestamp();
            Source=source;Category=category;Occupancy=occupancy;Capacity=capacity;
            Processes=processes;Threads=threads;Requests=requests;Transfers=transfers;ProcessStarts=starts;Unresolved=unresolved;
            Pending=pending;Profiles=profiles;Owners=owners;EventQpc=eventQpc;
            CallingManagedThreadId=System.Threading.Thread.CurrentThread.ManagedThreadId;EndedAtUtc=DateTime.UtcNow;
            ObservationMs=(System.Diagnostics.Stopwatch.GetTimestamp()-at)*1000.0/System.Diagnostics.Stopwatch.Frequency;
        }
        public Dictionary<string,object> ToMetadata(){return new Dictionary<string,object>{
            {"source",Source},{"category",Category},{"occupancy",Occupancy},{"capacity",Capacity},
            {"processes",Processes},{"threads",Threads},{"requests",Requests},{"transfers",Transfers},{"process_starts",ProcessStarts},{"unresolved",Unresolved},
            {"pending",Pending},{"profiles",Profiles},{"owners",Owners},{"eventQpc",EventQpc},
            {"startedAtUtc",StartedAtUtc.ToString("o")},{"endedAtUtc",EndedAtUtc.ToString("o")},{"observationMs",ObservationMs},
            {"callingManagedThreadId",CallingManagedThreadId},{"deliveryCertified",false}};}
    }
    public enum DiskSampleState { Valid, Baseline, Unavailable, Stopped, Ambiguous }
    // Passive immutable facts for one consumed rolling interval. Counts classify
    // completion ownership, not bytes, transport loss or native delivery. This
    // common numeric model is also compiled by standalone accounting fixtures.
    public sealed class DiskAccountingObservation {
        public readonly bool AccountingComplete, IntervalConsumed;
        public readonly int UnknownCompletions, OwnedUnresolvedCompletions, ExcludedUnrelatedCompletions;
        internal DiskAccountingObservation(bool complete,int unknown,int owned,int unrelated) {
            AccountingComplete=complete; IntervalConsumed=true;
            UnknownCompletions=unknown; OwnedUnresolvedCompletions=owned; ExcludedUnrelatedCompletions=unrelated;
        }
    }
    public sealed class DiskProcessIdentity {
        public readonly int Pid;
        public readonly long StartedUtc;
        public DiskProcessIdentity(int pid, long startedUtc) {
            if (pid <= 0 || startedUtc <= 0) throw new ArgumentException("Invalid disk process identity.");
            Pid = pid; StartedUtc = startedUtc;
        }
    }
    public sealed class DiskProfileOwnership {
        public readonly string Prefix, Generation;
        private readonly DiskProcessIdentity[] identities;
        public DiskProcessIdentity[] Identities { get { return (DiskProcessIdentity[])identities.Clone(); } }
        public DiskProfileOwnership(string prefix, string generation, DiskProcessIdentity[] processes) {
            if (String.IsNullOrWhiteSpace(prefix) || prefix.Length > 88 || String.IsNullOrWhiteSpace(generation) || generation.Length > 128 || processes == null || processes.Length > 4096)
                throw new ArgumentException("Invalid disk profile ownership bounds.");
            var pids = new HashSet<int>();
            foreach (var process in processes) if (process == null || !pids.Add(process.Pid)) throw new ArgumentException("Null or duplicate owned PID.");
            Prefix = prefix; Generation = generation; identities = (DiskProcessIdentity[])processes.Clone();
        }
    }
    public sealed class DiskTransferTotal {
        public readonly int DiskNumber;
        public readonly double ReadBytes, WriteBytes;
        internal DiskTransferTotal(int diskNumber, double read, double write) { DiskNumber = diskNumber; ReadBytes = read; WriteBytes = write; }
    }
    public sealed class DiskActivityFrame {
        public readonly string Prefix, Generation, Detail;
        public readonly DiskSampleState State;
        public readonly double StartSeconds, EndSeconds;
        public readonly double? ReadBytesPerSecond, WriteBytesPerSecond;
        private readonly DiskTransferTotal[] disks;
        public DiskTransferTotal[] Disks { get { return (DiskTransferTotal[])disks.Clone(); } }
        internal DiskActivityFrame(string prefix, string generation, DiskSampleState state, double start, double end, DiskTransferTotal[] totals, string detail) {
            Prefix = prefix; Generation = generation; State = state; StartSeconds = start; EndSeconds = end; Detail = detail;
            disks = (DiskTransferTotal[])totals.Clone();
            if (state == DiskSampleState.Valid) {
                double read = 0, write = 0;
                foreach (var total in totals) { read += total.ReadBytes; write += total.WriteBytes; }
                ReadBytesPerSecond = read / (end - start); WriteBytesPerSecond = write / (end - start);
            }
        }
    }

    // Passive accounting only. A native provider must resolve issuing-thread ownership
    // and certify complete delivery through each interval before calling CompleteInterval.
    // No file paths, raw buffers, process handles, trace sessions or threads are retained.
    public sealed class ProfileDiskActivity {
        private sealed class Profile {
            internal DiskProfileOwnership Ownership;
            internal long Epoch;
            internal double Since, Previous = -1;
            internal DiskSampleState OwnershipState;
        }
        private sealed class Transfer {
            internal string Prefix;
            internal long Epoch;
            internal double Seconds;
            internal int Disk;
            internal uint Bytes;
            internal bool Write;
        }
        private sealed class Totals { internal double Read, Write; }
        private readonly object gate = new object();
        private readonly Dictionary<string, Profile> profiles = new Dictionary<string, Profile>(StringComparer.Ordinal);
        private readonly Dictionary<int, Profile> owners = new Dictionary<int, Profile>();
        private readonly Transfer[] pending;
        private int count;
        private long nextEpoch;
        private double sealedThrough, ownershipThrough;
        private bool failed;
        private string failure = "";
        private DiskCapacitySnapshot capacitySnapshot;
        public DiskCapacitySnapshot GetCapacitySnapshot(){lock(gate){return capacitySnapshot;}}
        public string FailureDetail {get{lock(gate){return failure;}}}
        private DiskActivityFrame[] latest = new DiskActivityFrame[0];
        public readonly int EventCapacity, ProfileLimit, IdentityLimit, DiskLimit;
        public ProfileDiskActivity(double startSeconds) : this(startSeconds, 16384, 64, 4096, 64) { }
        public ProfileDiskActivity(double startSeconds, int eventCapacity, int profileLimit, int identityLimit, int diskLimit) {
            Time(startSeconds);
            if (eventCapacity < 2 || eventCapacity > 65536 || profileLimit < 1 || profileLimit > 64 || identityLimit < 1 || identityLimit > 4096 || diskLimit < 1 || diskLimit > 128)
                throw new ArgumentException("Disk accounting bounds exceeded.");
            sealedThrough = ownershipThrough = startSeconds;
            EventCapacity = eventCapacity; ProfileLimit = profileLimit; IdentityLimit = identityLimit; DiskLimit = diskLimit;
            pending = new Transfer[eventCapacity];
        }
        private static void Time(double seconds) { if (Double.IsNaN(seconds) || Double.IsInfinity(seconds) || seconds < 0) throw new ArgumentException("Invalid disk event time."); }
        private void Fail(string reason,string category="other",int? occupancy=null,int? capacity=null) {
            // Copy first cause under the same gate before pending is cleared.
            // Later adapter MarkUnavailable calls cannot rewrite this receipt.
            if(capacitySnapshot==null)capacitySnapshot=new DiskCapacitySnapshot("ledger",category,occupancy,capacity,
                null,null,null,null,null,null,count,profiles.Count,owners.Count,null);
            failed = true; failure = reason; Array.Clear(pending, 0, pending.Length); count = 0;
            var frames = new List<DiskActivityFrame>();
            foreach (var profile in profiles.Values) frames.Add(Empty(profile, DiskSampleState.Unavailable, Math.Max(sealedThrough, ownershipThrough), reason));
            latest = frames.ToArray();
        }
        private static bool Same(DiskProfileOwnership left, DiskProfileOwnership right) {
            if (left.Generation != right.Generation) return false;
            var a = left.Identities; var b = right.Identities;
            if (a.Length != b.Length) return false;
            var map = new Dictionary<int, long>(); foreach (var process in a) map.Add(process.Pid, process.StartedUtc);
            foreach (var process in b) { long started; if (!map.TryGetValue(process.Pid, out started) || started != process.StartedUtc) return false; }
            return true;
        }
        public void UpdateOwnership(DiskProfileOwnership[] requested, double seconds) {
            Time(seconds);
            if (requested == null || requested.Length > ProfileLimit) throw new ArgumentException("Too many disk profiles.");
            var names = new HashSet<string>(StringComparer.Ordinal); int identities = 0;
            foreach (var request in requested) {
                if (request == null || !names.Add(request.Prefix)) throw new ArgumentException("Null or duplicate disk profile.");
                identities += request.Identities.Length;
            }
            if (identities > IdentityLimit) throw new ArgumentException("Too many disk process identities.");
            lock (gate) {
                if (seconds < ownershipThrough || seconds < sealedThrough) throw new ArgumentException("Ownership time moved backwards.");
                ownershipThrough = seconds;
                var oldStates = new Dictionary<string, DiskSampleState>(StringComparer.Ordinal);
                var oldEpochs = new Dictionary<string, long>(StringComparer.Ordinal);
                foreach (var pair in profiles) oldStates.Add(pair.Key, pair.Value.OwnershipState);
                foreach (var pair in profiles) oldEpochs.Add(pair.Key, pair.Value.Epoch);
                var oldFrames = new Dictionary<string, DiskActivityFrame>(StringComparer.Ordinal);
                foreach (var frame in latest) oldFrames.Add(frame.Prefix, frame);
                foreach (var prefix in new List<string>(profiles.Keys)) if (!names.Contains(prefix)) profiles.Remove(prefix);
                foreach (var request in requested) {
                    Profile profile;
                    if (!profiles.TryGetValue(request.Prefix, out profile) || !Same(profile.Ownership, request)) {
                        profile = new Profile { Ownership = request, Epoch = ++nextEpoch, Since = seconds };
                        profiles[request.Prefix] = profile;
                    }
                    profile.OwnershipState = request.Identities.Length == 0 ? DiskSampleState.Stopped : DiskSampleState.Valid;
                }
                owners.Clear(); var conflicts = new HashSet<int>();
                foreach (var profile in profiles.Values) foreach (var process in profile.Ownership.Identities) {
                    Profile previous;
                    if (owners.TryGetValue(process.Pid, out previous)) { previous.OwnershipState = profile.OwnershipState = DiskSampleState.Ambiguous; conflicts.Add(process.Pid); }
                    else owners.Add(process.Pid, profile);
                }
                foreach (int pid in conflicts) owners.Remove(pid);
                foreach (var pair in profiles) {
                    DiskSampleState previous;
                    if (oldStates.TryGetValue(pair.Key, out previous) && previous != pair.Value.OwnershipState) {
                        pair.Value.Epoch = ++nextEpoch; pair.Value.Previous = -1; pair.Value.Since = seconds;
                    }
                }
                // Compact events for removed/restarted profiles immediately. They may
                // never be reassigned to a new runtime or held until a distant expiry.
                int retained = 0;
                for (int i = 0; i < count; i++) {
                    Profile profile; var transfer = pending[i];
                    if (profiles.TryGetValue(transfer.Prefix, out profile) && profile.Epoch == transfer.Epoch && profile.OwnershipState == DiskSampleState.Valid) pending[retained++] = transfer;
                }
                Array.Clear(pending, retained, count - retained); count = retained;
                // An old published frame must not remain visible after ownership changes.
                var frames = new List<DiskActivityFrame>();
                foreach (var profile in profiles.Values) {
                    long epoch; DiskActivityFrame frame;
                    if (oldEpochs.TryGetValue(profile.Ownership.Prefix, out epoch) && epoch == profile.Epoch && oldFrames.TryGetValue(profile.Ownership.Prefix, out frame)) frames.Add(frame);
                    else frames.Add(Empty(profile, DiskSampleState.Baseline, seconds, "Ownership updated; next complete interval required."));
                }
                latest = frames.ToArray();
            }
        }
        private DiskActivityFrame Empty(Profile profile, DiskSampleState state, double end, string detail) {
            if (profile.OwnershipState != DiskSampleState.Valid) state = profile.OwnershipState;
            else if (failed) { state = DiskSampleState.Unavailable; detail = failure; }
            return new DiskActivityFrame(profile.Ownership.Prefix, profile.Ownership.Generation, state, Math.Max(profile.Since, sealedThrough), end, new DiskTransferTotal[0], detail);
        }
        // Only physical DiskIo completion events belong here. Caller supplies a
        // verified PID+creation identity, never the completion thread's guessed PID.
        public bool RecordCompletion(int pid, long startedUtc, int diskNumber, uint bytes, bool write, double requestSeconds, double completionSeconds) {
            Time(requestSeconds); Time(completionSeconds);
            if (diskNumber < 0 || completionSeconds < requestSeconds) throw new ArgumentException("Invalid disk completion.");
            lock (gate) {
                if (failed) return false;
                Profile profile;
                if (!owners.TryGetValue(pid, out profile) || profile.OwnershipState != DiskSampleState.Valid) return false;
                bool matches = false;
                foreach (var identity in profile.Ownership.Identities) if (identity.Pid == pid && identity.StartedUtc == startedUtc) { matches = true; break; }
                if (!matches || requestSeconds < profile.Since) return false;
                if (completionSeconds <= sealedThrough) { Fail("A disk event arrived after its interval was closed; delivery is incomplete."); return false; }
                if (count == pending.Length) { Fail("Disk event capacity exceeded; interval is incomplete.","events",count,EventCapacity); return false; }
                pending[count++] = new Transfer { Prefix = profile.Ownership.Prefix, Epoch = profile.Epoch, Seconds = completionSeconds, Disk = diskNumber, Bytes = bytes, Write = write };
                return true;
            }
        }
        public void MarkUnavailable(string reason) {
            if (String.IsNullOrWhiteSpace(reason) || reason.Length > 256) throw new ArgumentException("Invalid disk provider failure.");
            lock (gate) {
                Fail(reason); var frames = new List<DiskActivityFrame>();
                foreach (var profile in profiles.Values) frames.Add(Empty(profile, DiskSampleState.Unavailable, Math.Max(sealedThrough, ownershipThrough), reason));
                latest = frames.ToArray();
            }
        }
        // Rolling accounting may discard a delivered attribution-gap window
        // without forgetting when unchanged owners became valid. Requests that
        // were already in flight still carry their verified initiation identity.
        internal void RecoverAttributionGap(double seconds) {
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="refused";
            try {
                Time(seconds);
                lock(gate){
                    if(!failed || seconds!=ownershipThrough || seconds<=sealedThrough)throw new InvalidOperationException("Attribution gap recovery requires an advancing discarded window.");
                    Array.Clear(pending,0,pending.Length);count=0;failed=false;failure="";capacitySnapshot=null;sealedThrough=seconds;
                    var frames=new List<DiskActivityFrame>();
                    foreach(var profile in profiles.Values){
                        if(profile.Previous>=0)profile.Previous=seconds;
                        frames.Add(Empty(profile,DiskSampleState.Baseline,seconds,"Attribution gap discarded; next complete window required."));
                    }
                    latest=frames.ToArray();
                }
                outcome="completed";
            } finally {
                try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("ProfileDiskActivity.cs","Reset disk accounting after an interval with unknown ownership",
                        "Recovery needs a discarded interval ending at the current ownership time. The ledger did not reset. Refresh ownership and start a new baseline.",started,outcome);
                } catch { }
            }
        }
        public void ResetSession(double seconds) {
            Time(seconds);
            lock (gate) {
                if (seconds < sealedThrough || seconds < ownershipThrough) throw new ArgumentException("Disk session restart time moved backwards.");
                Array.Clear(pending, 0, pending.Length); count = 0; failed = false; failure = ""; capacitySnapshot=null;
                sealedThrough = ownershipThrough = seconds;
                foreach (var profile in profiles.Values) { profile.Since = seconds; profile.Previous = -1; profile.Epoch = ++nextEpoch; }
                var frames = new List<DiskActivityFrame>();
                foreach (var profile in profiles.Values) frames.Add(Empty(profile, DiskSampleState.Baseline, seconds, "Disk provider restarted; baseline required."));
                latest = frames.ToArray();
            }
        }
        public void CompleteInterval(double throughSeconds) {
            Time(throughSeconds);
            lock (gate) {
                if (throughSeconds <= sealedThrough) throw new ArgumentException("Disk interval must advance.");
                if (throughSeconds < ownershipThrough) throw new ArgumentException("Disk interval precedes current ownership.");
                var totals = new Dictionary<string, Dictionary<int, Totals>>(StringComparer.Ordinal);
                foreach (var profile in profiles.Values) totals.Add(profile.Ownership.Prefix, new Dictionary<int, Totals>());
                int retained = 0;
                for (int i = 0; i < count; i++) {
                    var transfer = pending[i];
                    if (transfer.Seconds > throughSeconds) { pending[retained++] = transfer; continue; }
                    var disks = totals[transfer.Prefix]; Totals total;
                    if (!disks.TryGetValue(transfer.Disk, out total)) {
                        if (disks.Count == DiskLimit) { Fail("Physical disk count exceeded; interval is incomplete.","disks",disks.Count,DiskLimit); break; }
                        total = new Totals(); disks.Add(transfer.Disk, total);
                    }
                    if (transfer.Write) total.Write += transfer.Bytes; else total.Read += transfer.Bytes;
                }
                if (!failed) { Array.Clear(pending, retained, count - retained); count = retained; }
                var frames = new List<DiskActivityFrame>();
                foreach (var profile in profiles.Values) {
                    var state = profile.Previous < 0 ? DiskSampleState.Baseline : DiskSampleState.Valid;
                    if (profile.OwnershipState != DiskSampleState.Valid) state = profile.OwnershipState;
                    else if (failed) state = DiskSampleState.Unavailable;
                    var disks = new List<DiskTransferTotal>();
                    if (state == DiskSampleState.Valid) foreach (var pair in totals[profile.Ownership.Prefix]) disks.Add(new DiskTransferTotal(pair.Key, pair.Value.Read, pair.Value.Write));
                    disks.Sort(delegate(DiskTransferTotal a, DiskTransferTotal b) { return a.DiskNumber.CompareTo(b.DiskNumber); });
                    frames.Add(new DiskActivityFrame(profile.Ownership.Prefix, profile.Ownership.Generation, state,
                        profile.Previous < 0 ? profile.Since : profile.Previous, throughSeconds, disks.ToArray(), failed ? failure : ""));
                    profile.Previous = throughSeconds;
                }
                sealedThrough = throughSeconds; latest = frames.ToArray();
            }
        }
        public DiskActivityFrame[] Snapshot() { lock (gate) { return (DiskActivityFrame[])latest.Clone(); } }
        public int PendingCount { get { lock (gate) { return count; } } }
        public int ActiveProfiles { get { lock (gate) { return profiles.Count; } } }
        public bool Failed { get { lock (gate) { return failed; } } }
    }
}
