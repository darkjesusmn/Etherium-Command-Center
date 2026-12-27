using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace Ecc {
    public sealed class ProfileDiskCaptureResult {
        public readonly bool Certified;
        public readonly string Detail;
        public readonly double StartSeconds, EndSeconds;
        public readonly DiskAccountingObservation Observation;
        public readonly double? CorrelationExecutionMs, AccountingExecutionMs;
        private readonly DiskActivityFrame[] frames;
        public DiskActivityFrame[] Frames { get { return (DiskActivityFrame[])frames.Clone(); } }
        internal ProfileDiskCaptureResult(bool certified, string detail, double start, double end, DiskActivityFrame[] values)
            : this(certified,detail,start,end,values,null,null,null) { }
        internal ProfileDiskCaptureResult(bool certified,string detail,double start,double end,DiskActivityFrame[] values,DiskAccountingObservation observation,double? correlationMs,double? accountingMs) {
            Certified = certified; Detail = detail; StartSeconds = start; EndSeconds = end;
            frames = (DiskActivityFrame[])values.Clone();
            Observation=observation;CorrelationExecutionMs=correlationMs;AccountingExecutionMs=accountingMs;
        }
    }
    // A one-shot bridge from a naturally drained finite trace to profile rates.
    // This does not manufacture an ongoing watermark from buffer callbacks.
    // Caller captures ownership after verification/warmup and again after stop.
    public sealed class ProfileDiskCapture {
        private readonly object gate = new object();
        private readonly DiskTraceSession session;
        private readonly DiskTraceCorrelation correlation;
        private readonly DiskProfileOwnership[] ownership;
        private readonly long startQpc;
        private ProfileDiskCaptureResult completed;
        private DiskCapacitySnapshot capacitySnapshot;
        public DiskCapacitySnapshot GetCapacitySnapshot(){lock(gate){return capacitySnapshot;}}
        public ProfileDiskCapture(DiskTraceSession owner, DiskTraceCorrelation sink, DiskProfileOwnership[] profiles, long start) {
            if (owner == null || sink == null || profiles == null || start <= 1 || profiles.Length > 64)
                throw new ArgumentException("Invalid finite disk capture.");
            session = owner; correlation = sink; ownership = (DiskProfileOwnership[])profiles.Clone(); startQpc = start;
            // Validate ownership bounds/duplicates before any trace batch is consumed.
            var validator = new ProfileDiskActivity(Seconds(start - 1));
            validator.UpdateOwnership(ownership, Seconds(start - 1));
            foreach (var profile in ownership) foreach (var process in profile.Identities)
                if (!sink.HasVerifiedLifetimeAt(process.Pid, process.StartedUtc, start))
                    throw new InvalidOperationException("Every owned disk process must have a verified lifetime before the measured window starts.");
        }
        private static double Seconds(long qpc) { return (double)qpc / Stopwatch.Frequency; }
        private ProfileDiskCaptureResult Refuse(string detail, double end) {
            var ledger = new ProfileDiskActivity(Seconds(startQpc));
            ledger.UpdateOwnership(ownership, Seconds(startQpc));
            ledger.MarkUnavailable(detail);
            return new ProfileDiskCaptureResult(false, detail, Seconds(startQpc), end, ledger.Snapshot());
        }
        public ProfileDiskCaptureResult Complete(DiskProfileOwnership[] current) {
            var report = DiskTiming.Report;
            if (report == null) return CompleteCore(current);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = CompleteCore(current);
                failed = !value.Certified;
                return value;
            } finally { report("Sampler.ProfileDiskCapture", started, failed); }
        }
        private ProfileDiskCaptureResult CompleteCore(DiskProfileOwnership[] current) {
            lock (gate) {
                // A consumed batch must never be replaced by a second empty/zero rate.
                if (completed != null) return completed;
                if (!session.TransportDrained)
                    return Refuse("Finite disk transport has not completed naturally without loss.", Seconds(startQpc));
                long end = session.SealStartedQpc;
                if (end <= startQpc || session.SealCompletedQpc < end || session.FinalStatistics == null || session.FinalStatistics.HasLoss)
                    return completed = Refuse("Disk capture timing/statistics are incomplete.", Seconds(startQpc));
                // Validate the second snapshot before taking the single-use batch.
                var ledger = new ProfileDiskActivity(Seconds(startQpc - 1));
                ledger.UpdateOwnership(ownership, Seconds(startQpc - 1));
                var validator = new ProfileDiskActivity(Seconds(end));
                validator.UpdateOwnership(current, Seconds(end));
                var batch = correlation.DrainBatch();
                if (batch.State.Failed || batch.State.UnresolvedCompletions != batch.Unresolved.LongLength || batch.State.Requests != batch.Pending.Length ||
                    batch.State.ResolvedCompletions != batch.Transfers.LongLength ||
                    batch.State.LastEventQpc > session.SealCompletedQpc)
                    return completed = Refuse("Disk attribution is incomplete, lost, or outside the capture clock.", Seconds(end));
                // Establish the ledger baseline exactly at the start of the measured
                // window, before feeding completions. Reader drain time is excluded.
                ledger.CompleteInterval(Seconds(startQpc));
                var targets = new Dictionary<int, long>();
                foreach (var profile in ownership) foreach (var process in profile.Identities) {
                    long existing;
                    if (targets.TryGetValue(process.Pid, out existing) && existing != process.StartedUtc)
                        return completed = Refuse("Conflicting captured process identities.", Seconds(end));
                    targets[process.Pid] = process.StartedUtc;
                }
                var keys = new Dictionary<int, ulong>();
                foreach (var birth in batch.ProcessStarts)
                    if (birth.TimestampQpc > startQpc && birth.TimestampQpc <= end && targets.ContainsKey((int)birth.ParentProcessId))
                        return completed = Refuse("Profile child process appeared inside the measured window; a new ownership baseline is required.", Seconds(end));
                // A matched initiation with an observed nonowned lifetime can
                // be excluded without verifying that unrelated process's birth.
                // Unknown issuers/missing initiations inside the window and all
                // unresolved owned events still invalidate the profile result.
                int outside = 0, unrelated = 0, blocked = 0;
                foreach (var activity in batch.Unresolved) {
                    if (activity.CompletionQpc <= startQpc || activity.CompletionQpc > end) { outside++; continue; }
                    if (activity.Pid > 0 && !targets.ContainsKey(activity.Pid)) { unrelated++; continue; }
                    blocked++;
                }
                foreach (var activity in batch.Pending) {
                    if (activity.RequestQpc > end) continue;
                    if (activity.Pid > 0 && !targets.ContainsKey(activity.Pid)) { unrelated++; continue; }
                    blocked++;
                }
                if (blocked != 0)
                    return completed = Refuse("Profile disk attribution incomplete: " + blocked +
                        " owned/unknown activities; " + unrelated + " proven unrelated; " + outside + " outside window.", Seconds(end));
                foreach (var transfer in batch.Transfers) {
                    long birth;
                    if (!targets.TryGetValue(transfer.Pid, out birth)) continue;
                    if (transfer.CompletionQpc <= startQpc || transfer.CompletionQpc > end) continue;
                    ulong key;
                    if (birth != transfer.StartedUtc || (keys.TryGetValue(transfer.Pid, out key) && key != transfer.ProcessKey))
                        return completed = Refuse("Owned process lifetime changed inside the disk window.", Seconds(end));
                    keys[transfer.Pid] = transfer.ProcessKey;
                    // Dropping an in-flight owned request would turn a partial total
                    // into a plausible zero/low reading. Refuse instead.
                    if (transfer.RequestQpc < startQpc || transfer.ProcessKey == 0 || transfer.RequestQpc > transfer.CompletionQpc)
                        return completed = Refuse("Owned disk transfer crosses an unverified window boundary.", Seconds(end));
                    ledger.RecordCompletion(transfer.Pid, transfer.StartedUtc, transfer.DiskNumber, transfer.Bytes,
                        transfer.Write, Seconds(transfer.RequestQpc), Seconds(transfer.CompletionQpc));
                    if (ledger.Failed) { capacitySnapshot=ledger.GetCapacitySnapshot(); return completed = Refuse(ledger.FailureDetail, Seconds(end)); }
                }
                // Restarted/removed/newly ambiguous ownership drops only its own
                // pending bytes. Stable unrelated profiles retain their totals.
                ledger.UpdateOwnership(current, Seconds(end));
                ledger.CompleteInterval(Seconds(end));
                capacitySnapshot=ledger.GetCapacitySnapshot();
                return completed = new ProfileDiskCaptureResult(true,
                    "Finite physical-disk window; profile ownership changes remain baseline/stopped/ambiguous.",
                    Seconds(startQpc), Seconds(end), ledger.Snapshot());
            }
        }
    }
}
