namespace Ecc.Desktop;

// One instance per desktop session. Only the host supplies Scope from current
// permissions and Pin from its own observations. No model text enters this API.
internal sealed class AgentDelegation(TimeProvider? time=null)
{
    internal sealed record Scope(string User,string Agent,string Profile,string Role,bool CanRead,bool CanAct);
    internal sealed record Pin(string Revision,int Pid,long Started,string GameIdentity="");
    internal sealed record Decision(bool Allowed,string Status,string Id="");
    internal sealed record Roster(int Count,long Observed,long Until);
    private sealed record Proposal(Scope Owner,Pin Target,string Id,long Created,long? Approved=null,long? Began=null,
        long? WatchFrom=null,long? LastPoll=null,long? Positive=null,long? Empty=null)
    {
        // This correlation value survives record copies but never authorizes a transition.
        internal string AuditId {get;}=Guid.NewGuid().ToString("N");
    }
    private readonly TimeProvider clock=time??TimeProvider.System;
    private static readonly TimeSpan GrantLifetime=TimeSpan.FromMinutes(15);
    private readonly object gate=new();
    private readonly HashSet<Guid> seen=[];
    private readonly Queue<long> recent=[];
    private Scope? grant;
    private long granted;
    private Proposal? pending;
    private long? lastQuery;

    private static bool Valid(Scope s)=>s.User=="DesktopOwner" &&
        s.Agent is "hermes" or "local" or "codex" or "chatgpt" or "claude" or "grok" &&
        s.Role is "Observer" or "Assistant" or "Operator" or "Autonomous" or "Administrator" &&
        s.Profile is {Length:>0 and <=32} && s.Profile.All(c=>char.IsAsciiLetterUpper(c)||char.IsAsciiDigit(c)||c is '_' or '-');
    private static bool Valid(Pin p)=>p.Pid>0 && p.Started>0 &&
        p.Revision is {Length:64} && p.Revision.All(char.IsAsciiHexDigitUpper);

    // Keep the actionable approval ticket out of every diagnostic sink.
    private Decision Audit(long start,Scope? actor,string operation,bool ok,string status,Proposal? item=null)
    {
        const string area="Agent delegation";
        var who=actor!=null&&Valid(actor)?$"{actor.User}/{actor.Agent}/{actor.Role} [{actor.Profile}]":"unassigned";
        var detail=$"{who} {operation} {item?.AuditId} {(item?.WatchFrom!=null?"last-player-out ":"")}{status}";
        DesktopTrace.Log("DEBUG",area,detail);
        DesktopTrace.Log(ok?"CONTEXT":"ERROR",area,detail);
        DesktopTrace.Log("PERF",area,detail,clock.GetElapsedTime(item?.Began??start).TotalMilliseconds);
        return new(ok,status,item?.Id??"");
    }

    private void Clear(long now,string reason)
    {
        if(pending is {Began:null} p){
            pending=null;
            Audit(now,p.Owner,"Stop",false,reason,p);
        }
        grant=null;
    }

    internal Decision Grant(Scope scope)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            if(!Valid(scope)||!scope.CanRead)return Audit(now,scope,"grant",false,"denied");
            if(pending?.Began!=null)return Audit(now,scope,"grant",false,"busy");
            Clear(now,"replaced");
            grant=scope;
            granted=now;
            return Audit(now,scope,"grant",true,"granted");
        }
    }

    internal Decision Revoke()
    {
        lock(gate){
            var now=clock.GetTimestamp();
            var owner=grant;
            Clear(now,"revoked");
            return Audit(now,owner,"disable",true,pending==null?"revoked":"already-running");
        }
    }

    private string? Check(Scope current,long now,bool action)
    {
        if(grant is not {} g)return "disabled";
        if(clock.GetElapsedTime(granted,now)>=GrantLifetime){
            Clear(now,"expired");
            return "expired";
        }
        if(g.User!=current.User||g.Agent!=current.Agent||g.Profile!=current.Profile)return "denied";
        if(!current.CanRead||g.CanAct&&!current.CanAct||current.Role!=g.Role){
            Clear(now,"revoked");
            return "revoked";
        }
        // An equivalent replacement grant must not reactivate work captured before disable.
        if(!ReferenceEquals(current,g)||action&&(!g.CanAct||g.Role=="Observer"))return "denied";
        if(pending is {Began:null} p && (clock.GetElapsedTime(p.Created,now)>=TimeSpan.FromSeconds(p.WatchFrom!=null?300:60)||
            p.Approved is long approved&&clock.GetElapsedTime(approved,now)>=TimeSpan.FromSeconds(30))){
            pending=null;
            Audit(now,p.Owner,"Stop",false,"expired",p);
            if(action)return "expired";
        }
        return null;
    }

    internal TimeSpan Remaining(Scope scope)
    {
        lock(gate)return ReferenceEquals(scope,grant)?GrantLifetime-clock.GetElapsedTime(granted):TimeSpan.Zero;
    }

    internal Decision Read(Scope scope)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            var denial=Check(scope,now,false);
            return Audit(now,scope,"inspect status",denial==null,denial??"allowed");
        }
    }

    // Reject duplicate or conflicting requests before a summary leaves the host.
    // Propose rechecks after the provider returns and alone creates a review ticket.
    internal Decision CanReview(Scope scope,Pin target,string requestId)=>CheckProposal(scope,target,"Stop",requestId,true);
    internal Decision Propose(Scope scope,Pin target,string action,string requestId)=>CheckProposal(scope,target,action,requestId,false);
    private Decision CheckProposal(Scope scope,Pin target,string action,string requestId,bool preview)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            Decision Deny(string reason)=>Audit(now,scope,"proposal",false,reason);
            if(Check(scope,now,true) is string denial)return Deny(denial);
            if(action=="StopWhenEmpty"&&scope.Role is not ("Operator" or "Autonomous"))return Deny("denied");
            if(action is not ("Stop" or "StopWhenEmpty")||!Valid(target)||requestId is not {Length:32}||
                !Guid.TryParseExact(requestId,"N",out var request)||request==Guid.Empty)return Deny("invalid");
            if(seen.Contains(request))return Deny("duplicate");
            if(pending!=null)return Deny("conflict");
            while(recent.TryPeek(out var first)&&clock.GetElapsedTime(first,now)>=TimeSpan.FromMinutes(1))recent.Dequeue();
            if(recent.Count>=5)return Deny("rate-limited");
            // Never evict an accepted request ID during a session.
            if(seen.Count>=256)return Deny("capacity");
            if(preview)return Audit(now,scope,"review Stop",true,"allowed");
            seen.Add(request);
            recent.Enqueue(now);
            pending=new(scope,target,Guid.NewGuid().ToString("N"),now);
            if(action=="StopWhenEmpty"){
                pending=pending with {WatchFrom=clock.GetUtcNow().ToUnixTimeMilliseconds()};
                return Audit(now,scope,"owner authorized graceful stop after departure",true,"waiting",pending);
            }
            return Audit(now,scope,"propose Stop for owner review",true,"pending",pending);
        }
    }

    internal Decision Approve(Scope scope,Pin target,string id)=>Transition(scope,target,id,"approve Stop");
    internal Decision Begin(Scope scope,Pin target,string id)=>Transition(scope,target,id,"begin Stop");
    internal Decision Cancel(Scope scope,string id)=>Transition(scope,null,id,"cancel Stop");

    private Decision Transition(Scope scope,Pin? target,string id,string operation)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            Decision Deny(string reason)=>Audit(now,scope,operation,false,reason);
            if(Check(scope,now,true) is string denial)return Deny(denial);
            if(pending is not {} p||p.Id!=id)return Deny("unknown");
            if(p.Began!=null)return Deny("already-running");
            if(operation=="cancel Stop"){
                pending=null;
                return Audit(now,scope,operation,true,"cancelled",p);
            }
            if(p.WatchFrom!=null)return Deny("conditional-only");
            if(target!=p.Target){
                pending=null;
                return Audit(now,scope,operation,false,"stale",p);
            }
            if(operation=="approve Stop"){
                if(p.Approved!=null)return Deny("duplicate");
                pending=p with {Approved=now};
                return Audit(now,scope,operation,true,"approved",pending);
            }
            if(p.Approved==null)return Deny("approval-required");
            pending=p with {Began=now};
            return Audit(now,scope,operation,true,"running",pending);
        }
    }

    // The fixed Players command is the only command allowed by this path.
    // A host timer alone never dispatches shutdown. Check each poll again at
    // the worker gate and require a newer, complete server-side zero count.
    internal Decision Query(Scope scope,Pin target,string? watchId)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            Decision Deny(string reason)=>Audit(now,scope,"query Players",false,reason);
            if(Check(scope,now,watchId!=null) is string denial)return Deny(denial);
            if(scope.Role is not ("Operator" or "Autonomous" or "Administrator")||!Valid(target))return Deny("denied");
            if(watchId!=null && (pending is not {WatchFrom:not null,Began:null} w||w.Id!=watchId))return Deny("unknown");
            if(watchId==null&&pending!=null)return Deny("conflict");
            if(pending is {} p&&p.Target!=target){
                pending=null;
                return Audit(now,scope,"query Players",false,"stale",p);
            }
            if(lastQuery is long at&&clock.GetElapsedTime(at,now)<TimeSpan.FromSeconds(2))return Deny("rate-limited");
            lastQuery=now;
            if(pending!=null)pending=pending with {LastPoll=now,Empty=null};
            return Audit(now,scope,"query Players",true,"allowed",pending);
        }
    }

    private bool Fresh(Pin target,Roster? roster){
        var utc=clock.GetUtcNow().ToUnixTimeMilliseconds();
        return roster is {Count:>=0} r&&r.Observed>=target.Started&&r.Observed<=utc&&
            utc-r.Observed<=15000&&r.Until>utc&&r.Until-r.Observed<=30000;
    }

    internal Decision Observe(Scope scope,Pin target,string? watchId,Roster? roster)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            if(Check(scope,now,watchId!=null) is string denial)return Audit(now,scope,"Players",false,denial);
            if(scope.Role is not ("Operator" or "Autonomous" or "Administrator")||!Valid(target))return Audit(now,scope,"Players",false,"denied");
            if(watchId==null)return Audit(now,scope,"Players",true,Fresh(target,roster)?"observed":"pending");
            if(pending is not {WatchFrom:long start,LastPoll:not null,Began:null} p||p.Id!=watchId)
                return Audit(now,scope,"Players",false,"unknown");
            if(p.Target!=target){
                pending=null;
                return Audit(now,scope,"Players",false,"stale",p);
            }
            pending=p with {LastPoll=null};
            if(roster!=null&&Fresh(target,roster)&&roster.Observed>=start){
                // A delayed occupied sample cannot move the departure threshold backwards.
                if(roster.Count>0)pending=pending with {Positive=Math.Max(p.Positive??start,roster.Observed)};
                else if(roster.Observed>p.Positive)pending=pending with {Empty=roster.Observed};
            }
            return Audit(now,scope,"Players",true,pending.Empty!=null?"empty":pending.Positive!=null?"occupied-seen":"waiting",pending);
        }
    }

    internal Decision BeginEmpty(Scope scope,Pin target,string id,Roster roster)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            if(Check(scope,now,true) is string denial)return Audit(now,scope,"conditional Stop",false,denial);
            if(pending is not {WatchFrom:not null,Positive:not null,Began:null} p||p.Id!=id)
                return Audit(now,scope,"conditional Stop",false,"unconfirmed");
            if(p.Target!=target){
                pending=null;
                return Audit(now,scope,"conditional Stop",false,"stale",p);
            }
            if(p.Empty!=roster.Observed||roster.Count!=0||!Fresh(target,roster))
                return Audit(now,scope,"conditional Stop",false,"unconfirmed");
            pending=p with {Began=now};
            return Audit(now,scope,"begin Stop after confirmed departure",true,"running",pending);
        }
    }

    internal Decision Finish(string id,bool success)
    {
        lock(gate){
            var now=clock.GetTimestamp();
            if(pending is not {Began:not null} p||p.Id!=id)return Audit(now,grant,"finish Stop",false,"unknown");
            pending=null;
            return Audit(now,p.Owner,"finish Stop",success,success?"confirmed":"failed",p);
        }
    }
}
