using System.Collections.Concurrent;
using System.Text.Json;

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
    internal void IssueWorkspace(string id,string payload,string prefix,LanGrant grant,Func<bool> valid){
        using var doc=JsonDocument.Parse(payload);
        var task=doc.RootElement;
        if(task.GetProperty("family").ValueEquals("manage")){
            if(prefix.Length!=0||grant.Role!="Owner")return;
            var operation=task.GetProperty("op").GetString() switch{
                "schedules"=>"List","save"=>"Save","pause"=>"Pause","resume"=>"Resume","delete"=>"Delete",_=>null
            };
            if(operation!=null)Issue(id,"schedule."+operation,prefix,grant,valid);
            return;
        }
        if(!task.GetProperty("family").ValueEquals("game"))return;
        var action=task.GetProperty("op").GetString() switch{
            "command"=>"send.command","chat"=>"send.chat","players"=>"players","check"=>"transport",_=>null
        };
        if(action!=null)Issue(id,action,prefix,grant,valid);
    }
    internal void Cancel(string id)=>pending.TryRemove(id,out _);
    // Consume only at the worker gate, after any wait for an earlier operation.
    internal bool AllowsSchedule(string id,string op)=>
        pending.TryRemove(id,out var item)&&item.Action=="schedule."+op&&
        item.Actor.Role=="Owner"&&item.Until>Environment.TickCount64&&item.Valid();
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
