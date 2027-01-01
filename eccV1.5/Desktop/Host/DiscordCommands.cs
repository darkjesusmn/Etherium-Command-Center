using System.Diagnostics;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed record DiscordOrigin(string MessageId,long SentAt,string Requester)
{
    internal Func<bool>? Current {get;init;}
    internal bool Fresh(long now)=>SentAt>=now-60000&&SentAt<=now+5000;
}

internal sealed partial class ServerChannel
{
    private int discordDispatchId;
    internal Task DrainDiscordAsync()=>discord?.DrainAsync()??Task.CompletedTask;

    // Only the Discord worker can reach this entry point. No console text, paths
    // or executable names are accepted. Use the same gate as local Server Control.
    private async Task<string> RunDiscordCommand(string prefix,string command,string revision,DiscordOrigin origin,Action<string> acknowledge)
    {
        string requester=origin.Requester;
        var kind=command switch {"start"=>"Start","stop"=>"Stop","restart"=>"Restart",
            "save"=>"Save","status"=>"Status","players"=>"Players","info"=>"Info","version"=>"Version",_=>throw new InvalidDataException()};
        bool change=kind is "Save" or "Start" or "Stop" or "Restart";
        string area=$"Discord · {kind} [{prefix}] · request {Interlocked.Increment(ref discordDispatchId)}";
        var clock=Stopwatch.StartNew();
        string Render(string key,string text)=>discord?.RenderReply(key,text,prefix,command,requester)??text;
        if(Exiting||PausedForRecovery)return Render("error","ECC is waiting for local recovery or shutdown.");
        if(change&&MaintenanceHeld)return Render("error","Check Operations → Maintenance before sending server commands.");
        pending++;
        bool acquired=false;
        try{
            acquired=await gate.WaitAsync(1200,shutdown);
            if(!acquired){
                DesktopTrace.Log("WARN",area,"Another server operation is active. No bot command was dispatched.");
                return Render("error","Server Control is busy. Try again shortly.");
            }
            if(Exiting||PausedForRecovery||shutdown.IsCancellationRequested||change&&MaintenanceHeld||origin.Current?.Invoke()==false){
                DesktopTrace.Log("WARN",area,"Discord access or server availability changed while queued. No command was sent.");
                return Render("error","Request cancelled. Check Discord and Server Control before retrying.");
            }
            if(failed || restoringConfig || updating.Contains(prefix) || worker is {HasExited:true})return Render("error","Server Control unavailable.");
            if(!origin.Fresh(DateTimeOffset.UtcNow.ToUnixTimeMilliseconds())){
                DesktopTrace.Log("ERROR",area,"The Discord request expired while waiting for Server Control. No command was sent.");
                return Render("error","The request expired. Check the current server before trying again.");
            }
            var line=JsonSerializer.Serialize(new {action="Discord",prefix,kind,enqueued=origin.SentAt,messageId=origin.MessageId,profileRevision=revision,requester,acknowledge=true});
            DesktopTrace.Log("DEBUG",area,"Approved bot request reached the desktop server worker.");
            using var packet=await Task.Run(()=>Exchange(line,progress=>{
                using var evt=JsonDocument.Parse(progress);
                if(evt.RootElement.TryGetProperty("ack",out var text)){
                    var ack=text.GetString()!;
                    if(discord!=null&&evt.RootElement.TryGetProperty("parts",out var parts))ack=discord.RenderVariant("received_"+command,ack,parts);
                    acknowledge(ack);
                }
            }),shutdown);
            var result=packet.RootElement;
            if(!result.TryGetProperty("servers",out var rows)){
                active=true;
                throw new InvalidDataException();
            }
            running.Clear();
            JsonElement? server=null;
            foreach(var row in rows.EnumerateArray()){
                string key=row.GetProperty("prefix").GetString()!;
                running.Add(key);
                if(key==prefix&&(!row.TryGetProperty("launcherPending",out var launcher)||launcher.ValueKind!=JsonValueKind.True))server=row;
            }
            active=running.Count>0;
            discord?.ForwardServerUpdate(result);
            if(result.TryGetProperty("discordEvents",out var events))discord?.RouteEvents(events);
            var formatted=result.TryGetProperty("discordText",out var response)?response.GetString():null;
            if(formatted!=null&&discord!=null&&result.TryGetProperty("discordParts",out var parts))
                formatted=discord.RenderVariant(result.TryGetProperty("discordTemplate",out var template)?template.GetString()??command:command,formatted,parts);
            if(!result.GetProperty("ok").GetBoolean()){
                DesktopTrace.Log("ERROR",area,"Server Control declined or could not confirm the request. Verify the profile revision and process state.");
                return Render("error",formatted??prefix+" · "+kind+" was not confirmed. Check ECC.");
            }
            DesktopTrace.Log("CONTEXT",area,"Server Control confirmed the bot request.");
            if(!string.IsNullOrWhiteSpace(formatted))return Render(result.TryGetProperty("discordTemplate",out var tag)?tag.GetString()??command:command,formatted);
            if(change)return Render(command,prefix+" · "+kind+" confirmed by ECC.");
            if(server==null)return Render("offlineStatus",prefix+" is not running under ECC.");
            string players=server.Value.TryGetProperty("players",out var count)?count+" players":"No recent player count.";
            return Render(command,prefix+(kind=="Players"?" · ":" is running · ")+players);
        }catch(Exception ex){
            if(change)active=true;
            DesktopTrace.Log("ERROR",area,"Discord server action interrupted ("+ex.GetType().Name+"). Check the server before retrying.");
            return Render("error","Could not verify server status. Check ECC.");
        }finally{
            if(acquired)gate.Release();
            pending--;
            DesktopTrace.Log("PERF",area,"Bot request completed",clock.Elapsed.TotalMilliseconds);
        }
    }
}
