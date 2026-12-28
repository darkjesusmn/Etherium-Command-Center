using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace Ecc {
    public sealed class ProfileDiskIntervalCandidate {
        public readonly bool AccountingComplete;
        public readonly bool IntervalConsumed;
        public readonly string Detail;
        public readonly long StartQpc,EndQpc;
        public readonly DiskAccountingObservation Observation;
        private readonly DiskActivityFrame[] frames;
        public DiskActivityFrame[] Frames {get{return (DiskActivityFrame[])frames.Clone();}}
        // This passive layer cannot establish native transport delivery.
        public bool PublicationAuthorized {get{return false;}}
        internal ProfileDiskIntervalCandidate(bool complete,string detail,long start,long end,DiskActivityFrame[] values,bool consumed=false,DiskAccountingObservation observation=null){AccountingComplete=complete;IntervalConsumed=consumed;Detail=detail;StartQpc=start;EndQpc=end;frames=(DiskActivityFrame[])values.Clone();Observation=observation;}
    }
    // Numeric rolling accounting only; no trace/thread/handle or worker integration.
    // Caller must not publish these candidates as native-certified drive rates.
    public sealed class RollingProfileDiskAccounting {
        private readonly object gate=new object();
        private readonly ProfileDiskActivity ledger;
        private readonly long frequency;
        private long boundary;
        private DiskProfileOwnership[] ownership;
        private readonly Dictionary<int,ulong> processKeys=new Dictionary<int,ulong>();
        private bool failed;
        public DiskCapacitySnapshot GetCapacitySnapshot(){lock(gate){return ledger.GetCapacitySnapshot();}}
        public bool Failed {get{lock(gate){return failed;}}}
        public RollingProfileDiskAccounting(DiskProfileOwnership[] profiles,long start):this(profiles,start,Stopwatch.Frequency){}
        public RollingProfileDiskAccounting(DiskProfileOwnership[] profiles,long start,long clockFrequency){
            if(start<=1 || clockFrequency<=0)throw new ArgumentException("Invalid rolling disk clock.");
            frequency=clockFrequency;boundary=start;
            ledger=new ProfileDiskActivity(Seconds(start-1));ledger.UpdateOwnership(profiles,Seconds(start-1));ledger.CompleteInterval(Seconds(start));
            ownership=(DiskProfileOwnership[])profiles.Clone();
        }
        private double Seconds(long qpc){return (double)qpc/frequency;}
        private ProfileDiskIntervalCandidate Refuse(string reason,long end){
            // Ledger rejection already owns the specific first cause. Preserve
            // its fixed pressure reason before the generic adapter marks failure.
            var pressure=ledger.GetCapacitySnapshot();
            if(ledger.Failed && pressure!=null && (pressure.Category=="events" || pressure.Category=="disks"))reason=ledger.FailureDetail;
            failed=true;ledger.MarkUnavailable(reason);
            return new ProfileDiskIntervalCandidate(false,reason,boundary,end,ledger.Snapshot());
        }
        private ProfileDiskIntervalCandidate ConsumeGap(long end,DiskProfileOwnership[] current,Dictionary<int,long> targets,DiskAccountingObservation observation){
            string reason="Disk attribution unavailable for this interval. Unresolved owned completions=" +
                observation.OwnedUnresolvedCompletions + ", unknown issuers=" + observation.UnknownCompletions + ".";
            ledger.UpdateOwnership(current,Seconds(end));ledger.MarkUnavailable(reason);
            var result=new ProfileDiskIntervalCandidate(false,reason,boundary,end,ledger.Snapshot(),true,observation);
            ledger.RecoverAttributionGap(Seconds(end));boundary=end;ownership=(DiskProfileOwnership[])current.Clone();
            var retained=new HashSet<int>();foreach(var profile in current)foreach(var identity in profile.Identities){long birth;if(targets.TryGetValue(identity.Pid,out birth) && birth==identity.StartedUtc)retained.Add(identity.Pid);}
            foreach(var pid in new List<int>(processKeys.Keys))if(!retained.Contains(pid))processKeys.Remove(pid);
            return result;
        }
        public ProfileDiskIntervalCandidate Evaluate(DiskCorrelationBatch batch,long end,DiskProfileOwnership[] current){
            var report = DiskTiming.Report;
            if (report == null) return EvaluateCore(batch, end, current);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = EvaluateCore(batch, end, current);
                failed = !value.IntervalConsumed;
                return value;
            } finally { report("Sampler.RollingProfileDiskAccounting", started, failed); }
        }
        private ProfileDiskIntervalCandidate EvaluateCore(DiskCorrelationBatch batch,long end,DiskProfileOwnership[] current){
            lock(gate){
                if(batch==null || end<=boundary)throw new ArgumentException("Rolling interval must advance with a batch.");
                // Validate before touching retained totals or consuming a candidate.
                var validator=new ProfileDiskActivity(Seconds(end));validator.UpdateOwnership(current,Seconds(end));
                if(failed)return new ProfileDiskIntervalCandidate(false,"Rolling accounting failed; a new baseline is required.",boundary,end,ledger.Snapshot());
                if(batch.State.Failed)return Refuse("Disk correlation failed; rolling interval unavailable.",end);
                var targets=new Dictionary<int,long>();
                foreach(var profile in ownership)foreach(var identity in profile.Identities){
                    long existing;if(targets.TryGetValue(identity.Pid,out existing) && existing!=identity.StartedUtc)return Refuse("Conflicting rolling process identities.",end);
                    targets[identity.Pid]=identity.StartedUtc;
                }
                foreach(var birth in batch.ProcessStarts){
                    if(birth.TimestampQpc<=boundary || birth.TimestampQpc>end)return Refuse("Process birth lies outside the delivered interval.",end);
                    if(targets.ContainsKey((int)birth.ParentProcessId))return Refuse("Owned child appeared; rolling ownership baseline must restart.",end);
                }
                bool ownershipGap=false;
                int unknownCount=0,ownedCount=0,unrelatedCount=0;
                foreach(var unknown in batch.Unresolved){
                    if(unknown.CompletionQpc<=boundary || unknown.CompletionQpc>end)return Refuse("Unresolved completion lies outside the delivered interval.",end);
                    if(unknown.Pid<=0){ownershipGap=true;unknownCount++;}
                    else if(targets.ContainsKey(unknown.Pid)){ownershipGap=true;ownedCount++;}
                    else unrelatedCount++;
                }
                foreach(var transfer in batch.Transfers){
                    if(transfer.CompletionQpc<=boundary || transfer.CompletionQpc>end)return Refuse("Completion crosses a consumed rolling boundary.",end);
                    long birth;if(!targets.TryGetValue(transfer.Pid,out birth))continue;
                    ulong key;
                    if(transfer.StartedUtc!=birth || transfer.ProcessKey==0 || transfer.RequestQpc<=0 || transfer.RequestQpc>transfer.CompletionQpc || (processKeys.TryGetValue(transfer.Pid,out key) && key!=transfer.ProcessKey))
                        return Refuse("Rolling completion identity or request timing is invalid.",end);
                    processKeys[transfer.Pid]=transfer.ProcessKey;
                    // Request may precede this interval; count bytes on completion
                    // with its original identity, not a reused completion thread.
                    try{
                        if(!ledger.RecordCompletion(transfer.Pid,transfer.StartedUtc,transfer.DiskNumber,transfer.Bytes,transfer.Write,Seconds(transfer.RequestQpc),Seconds(transfer.CompletionQpc)))
                            return Refuse("Rolling ledger refused an owned completion.",end);
                    }catch(ArgumentException){return Refuse("Rolling completion has invalid accounting fields.",end);}
                }
                // Pending initiations stay in correlation. They are not completed
                // bytes and are not silently converted into transfer totals.
                // Copy bounded numeric classifications before gap recovery clears
                // ledger totals. Consumed gaps advance exactly once as before.
                var observation=new DiskAccountingObservation(!ownershipGap,unknownCount,ownedCount,unrelatedCount);
                if(ownershipGap)return ConsumeGap(end,current,targets,observation);
                ledger.UpdateOwnership(current,Seconds(end));ledger.CompleteInterval(Seconds(end));
                if(ledger.Failed)return Refuse("Rolling ledger capacity or interval failed.",end);
                var result=new ProfileDiskIntervalCandidate(true,"Passive completion-based candidate; native delivery unverified.",boundary,end,ledger.Snapshot(),true,observation);
                boundary=end;ownership=(DiskProfileOwnership[])current.Clone();
                var retained=new HashSet<int>();foreach(var profile in ownership)foreach(var identity in profile.Identities){long oldBirth;if(targets.TryGetValue(identity.Pid,out oldBirth) && oldBirth==identity.StartedUtc)retained.Add(identity.Pid);}
                foreach(var pid in new List<int>(processKeys.Keys))if(!retained.Contains(pid))processKeys.Remove(pid);
                return result;
            }
        }
    }
}
