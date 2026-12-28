using System;

namespace Ecc {
    public sealed class DiskIntervalCheckpoint {
        public readonly Guid Session;
        public readonly long Sequence,StartQpc,EndQpc;
        public readonly bool HasLoss;
        internal readonly bool Synthetic;
        public bool NativeDeliveryCertified {get{return false;}}
        private DiskIntervalCheckpoint(Guid session,long sequence,long start,long end,bool loss,bool synthetic){
            if(session==Guid.Empty || sequence<=0 || start<=1 || end<=start)throw new ArgumentException("Invalid checkpoint identity or clock.");
            Session=session;Sequence=sequence;StartQpc=start;EndQpc=end;HasLoss=loss;Synthetic=synthetic;
        }
        public static DiskIntervalCheckpoint Unverified(Guid session,long sequence,long start,long end,bool loss){return new DiskIntervalCheckpoint(session,sequence,start,end,loss,false);}
        // Only same-assembly controlled fixtures can make test evidence. There is
        // deliberately no native-certified factory until transport proof exists.
        internal static DiskIntervalCheckpoint ForFixture(Guid session,long sequence,long start,long end,bool loss){return new DiskIntervalCheckpoint(session,sequence,start,end,loss,true);}
    }
    public sealed class DiskCheckpointCoordinator {
        private readonly object gate=new object();
        private readonly Guid session;
        private readonly DiskTraceCorrelation correlation;
        private readonly RollingProfileDiskAccounting accounting;
        private readonly bool fixtureMode;
        private long boundary,sequence;
        private bool failed;
        private string detail="Waiting for independently verified interval delivery.";
        public bool Failed {get{lock(gate){return failed;}}}
        public string Detail {get{lock(gate){return detail;}}}
        public long ConsumedBoundaryQpc {get{lock(gate){return boundary;}}}
        public long ConsumedSequence {get{lock(gate){return sequence;}}}
        public DiskCheckpointCoordinator(Guid sessionId,DiskTraceCorrelation sink,DiskProfileOwnership[] ownership,long start):this(sessionId,sink,ownership,start,false){}
        internal DiskCheckpointCoordinator(Guid sessionId,DiskTraceCorrelation sink,DiskProfileOwnership[] ownership,long start,bool testMode){
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="refused";
            try {
                if(sessionId==Guid.Empty || sink==null)throw new ArgumentException("Invalid checkpoint owner.");
                accounting=new RollingProfileDiskAccounting(ownership,start);
                foreach(var profile in ownership)foreach(var identity in profile.Identities)
                    if(!sink.HasVerifiedLifetimeAt(identity.Pid,identity.StartedUtc,start))throw new InvalidOperationException("Checkpoint baseline requires verified process creation identities.");
                session=sessionId;correlation=sink;boundary=start;fixtureMode=testMode;
                outcome="completed";
            } finally {
                try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("DiskCheckpointCoordinator.cs","Initialize disk checkpoints to track verified process lifetimes",
                        "ECC could not establish the checkpoint baseline. Refresh the capture session and verify the profile processes before retrying.",started,outcome);
                } catch { }
            }
        }
        // false + a candidate with IntervalConsumed=true means an unavailable
        // window advanced the checkpoint. It must not be replayed; subsequent
        // checkpoints use ConsumedBoundaryQpc/ConsumedSequence as usual.
        public bool TryEvaluate(DiskIntervalCheckpoint checkpoint,DiskProfileOwnership[] current,out ProfileDiskIntervalCandidate candidate){
            lock(gate){
                candidate=null;
                if(checkpoint==null)throw new ArgumentNullException("checkpoint");
                if(failed){detail="Checkpoint owner failed; a fresh verified baseline is required.";return false;}
                if(checkpoint.Session!=session || checkpoint.Sequence!=sequence+1 || checkpoint.StartQpc!=boundary){detail="Checkpoint session, sequence or contiguous boundary does not match owner.";return false;}
                if(checkpoint.HasLoss || correlation.Failed){failed=true;detail="Trace loss/correlation failure prevents checkpoint consumption.";return false;}
                if(!fixtureMode || !checkpoint.Synthetic){detail="Native interval delivery remains unverified; correlation facts retained.";return false;}
                // Validate ownership before draining facts; a malformed caller
                // snapshot can be corrected without losing the pending batch.
                if(current!=null)current=(DiskProfileOwnership[])current.Clone();
                var validator=new ProfileDiskActivity((double)checkpoint.EndQpc/System.Diagnostics.Stopwatch.Frequency);
                validator.UpdateOwnership(current,(double)checkpoint.EndQpc/System.Diagnostics.Stopwatch.Frequency);
                try{
                    DiskCorrelationBatch batch;
                    if(!correlation.TryTakeDeliveredBatchThrough(checkpoint.EndQpc,current,out batch)){
                        failed=correlation.Failed;
                        detail=failed?"Correlation failed before checkpoint consumption.":"Checkpoint ownership requires verified process creation identities at the interval end; facts retained.";
                        return false;
                    }
                    candidate=accounting.Evaluate(batch,checkpoint.EndQpc,current);
                    if(!candidate.AccountingComplete && !candidate.IntervalConsumed){failed=true;detail=candidate.Detail;return false;}
                    boundary=checkpoint.EndQpc;sequence=checkpoint.Sequence;
                    if(!candidate.AccountingComplete){detail="Synthetic delivery checkpoint consumed as an unavailable attribution window; native publication remains unauthorized.";return false;}
                    detail="Synthetic accounting checkpoint consumed; native publication remains unauthorized.";
                    return true;
                }catch(Exception){failed=true;detail="Checkpoint processing failed after validation; no batch replay permitted.";throw;}
            }
        }
    }
}
