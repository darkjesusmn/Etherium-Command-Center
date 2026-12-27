using System.Collections.Concurrent;

namespace Ecc.Desktop;

// The browser never receives a queue ticket. Only the trusted desktop bridges it
// between the local approval and the server worker's final dispatch.
internal sealed class LanTickets
{
    private sealed record Ticket(string Action,string Prefix,LanGrant Actor,Func<bool> Valid,long Until);
    private readonly ConcurrentDictionary<string,Ticket> pending=new();
    internal void Issue(string id,string action,string prefix,LanGrant grant,Func<bool> valid){
        long now=Environment.TickCount64;
        foreach(var pair in pending)if(pair.Value.Until<=now)Cancel(pair.Key);
        pending[id]=new(action,prefix,grant,valid,now+90000);
    }
    internal void Cancel(string id)=>pending.TryRemove(id,out _);
    internal void Clear()=>pending.Clear();
    internal string? Check(string id,string action,string prefix){
        bool preflight=action=="Preflight";
        if(!(preflight?pending.TryGetValue(id,out var item):pending.TryRemove(id,out item)))return null;
        var actor=item.Actor.Username+" device "+item.Actor.Device;
        if(item.Prefix==prefix&&item.Action==(preflight?"start":action.ToLowerInvariant())&&
            item.Until>Environment.TickCount64&&item.Valid())return actor;
        Cancel(id);
        DesktopTrace.Log("WARN","Browser access",$"Denied queued {item.Action} for {item.Prefix} by {actor}. Check current permissions and session.");
        return null;
    }
}
