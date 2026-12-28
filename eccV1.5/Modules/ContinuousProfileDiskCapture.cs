using System;
using System.Diagnostics;

namespace Ecc {
    // One long-lived native session, completion-time accounting, contiguous
    // delivered intervals. Neither sleep nor a successful flush certifies one.
    public sealed class ContinuousProfileDiskCapture {
        private readonly DiskTraceSession session;
        private readonly DiskTraceCorrelation correlation;
        private readonly RollingProfileDiskAccounting accounting;
        private readonly long start;
        private long boundary;
        private bool baseline;
        public DiskCapacitySnapshot GetCapacitySnapshot(){return accounting.GetCapacitySnapshot();}
        public long BoundaryQpc { get { return boundary; } }
        public ContinuousProfileDiskCapture(DiskTraceSession owner, DiskTraceCorrelation sink, DiskProfileOwnership[] profiles, long startQpc) {
            if (owner == null || sink == null || profiles == null || startQpc <= 1) throw new ArgumentException("Invalid continuous disk owner.");
            foreach (var profile in profiles) foreach (var identity in profile.Identities)
                if (!sink.HasVerifiedLifetimeAt(identity.Pid, identity.StartedUtc, startQpc))
                    throw new InvalidOperationException("Continuous baseline requires verified process lifetimes.");
            session = owner; correlation = sink; start = boundary = startQpc;
            accounting = new RollingProfileDiskAccounting(profiles, startQpc);
        }
        public bool TryComplete(DiskProfileOwnership[] current, out ProfileDiskCaptureResult result) {
            var report = DiskTiming.Report;
            if (report == null) return TryCompleteCore(current, out result);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = TryCompleteCore(current, out result);
                failed = value && !result.Certified;
                return value;
            } finally { report("Sampler.ContinuousProfileDiskCapture", started, failed); }
        }
        private bool TryCompleteCore(DiskProfileOwnership[] current, out ProfileDiskCaptureResult result) {
            result = null;
            long end;
            if (!session.TryGetDeliveredBoundary(out end) || end <= boundary) return false;
            return ConsumeDelivered(end, current, out result);
        }
        private InvalidOperationException DeliveryFailure(string stage) {
            // A callback can fail after the worker's preflight check.
            var state = correlation.Snapshot();
            return new InvalidOperationException(state.Failed ? "Disk trace failed: " + state.Failure :
                "Continuous " + stage + " ownership is no longer verified.");
        }
        // Same-assembly fixtures exercise numeric accounting without asserting
        // native delivery. Production enters only through the owned reader above.
        internal bool ConsumeDelivered(long end, DiskProfileOwnership[] current, out ProfileDiskCaptureResult result) {
            result = null;
            if (end <= boundary) return false;
            long correlationAt=Stopwatch.GetTimestamp();
            if (!baseline) {
                DiskCorrelationBatch ignored;
                if (!correlation.TryTakeDeliveredBatchThrough(start, current, out ignored))
                    throw DeliveryFailure("baseline");
                baseline = true;
            }
            DiskCorrelationBatch batch;
            if (!correlation.TryTakeDeliveredBatchThrough(end, current, out batch))
                throw DeliveryFailure("interval");
            long accountingAt=Stopwatch.GetTimestamp();
            var candidate = accounting.Evaluate(batch, end, current);
            long accountedAt=Stopwatch.GetTimestamp();
            if (!candidate.IntervalConsumed) throw new InvalidOperationException(candidate.Detail);
            boundary = end;
            result = new ProfileDiskCaptureResult(true,
                candidate.AccountingComplete ? "Continuous physical-disk interval delivered; bytes counted on completion." : candidate.Detail,
                (double)candidate.StartQpc / Stopwatch.Frequency, (double)end / Stopwatch.Frequency, candidate.Frames,candidate.Observation,
                (accountingAt-correlationAt)*1000.0/Stopwatch.Frequency,(accountedAt-accountingAt)*1000.0/Stopwatch.Frequency);
            // Result certification describes the admitted transport boundary.
            // Observation and frames independently describe accounting and
            // profile attribution; a consumed unavailable interval is not zero.
            return true;
        }
    }
}
