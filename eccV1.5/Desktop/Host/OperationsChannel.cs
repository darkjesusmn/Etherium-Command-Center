using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    // The native session owns timekeeping. Rendering, navigation and sleeping
    // WebView timers cannot start a second scheduler or interrupt a claimed run.
    private long? nextDue;
    private bool scheduleReady;
    private async Task WatchSchedules(CoreWebView2 core,Uri home)
    {
        try{
            var path=Path.Combine(dataRoot,"Config","DesktopOperations.json");
            long check=0;
            while(!shutdown.IsCancellationRequested && !failed){
                await Task.Delay(500,shutdown);
                if(MaintenanceHeld){check=0;continue;}
                var now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
                var rescan=Environment.TickCount64>=check;
                if(!rescan && (!scheduleReady || !(nextDue<=now)))continue;
                if(rescan){
                    check=Environment.TickCount64+30000;
                    if(!await Task.Run(()=>File.Exists(path),shutdown))continue;
                }
                if(shutdown.IsCancellationRequested || updating.Count!=0 || Exiting || PausedForRecovery)continue;
                if(MaintenanceHeld||DispatchBusy){check=0;continue;}
                _=ScheduleExchange(core,home,0,"Tick","{\"action\":\"Operations\",\"op\":\"Tick\"}",page);
            }
        }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){}
        catch(Exception ex){DesktopTrace.Log("ERROR","Operations","Scheduler stopped ("+ex.GetType().Name+"). Reopen ECC to resume checks.");}
    }

    private static bool ValidScheduleRequest(JsonElement body,JsonElement input,string? op)
    {
        // Refuse extra instructions before projection. Never silently drop a
        // requested backup or file operation and run the remaining action.
        var names=new HashSet<string>(StringComparer.Ordinal);
        foreach(var field in body.EnumerateObject())
            if(!names.Add(field.Name)||field.Name is not ("type" or "requestId" or "profile"))return false;
        names.Clear();
        foreach(var field in input.EnumerateObject()){
            if(!names.Add(field.Name)||field.Value.ValueKind is JsonValueKind.Object or JsonValueKind.Array)return false;
            if(field.Name=="op")continue;
            if(field.Name=="lanWorkspace"){
                if(op=="Run"||field.Value.ValueKind!=JsonValueKind.String||string.IsNullOrWhiteSpace(field.Value.GetString()))return false;
                continue;
            }
            if(op is "List")return false;
            if(field.Name is "id" or "version")continue;
            if(op is not ("Save" or "Run"))return false;
            if(field.Name is "prefix" or "profileRevision")continue;
            if(field.Name=="kind"){
                if(field.Value.ValueKind!=JsonValueKind.String||field.Value.GetString() is not ("Start" or "Stop" or "Restart"))return false;
                continue;
            }
            if(op=="Run" ? field.Name is not ("pid" or "started" or "gameIdentity")
                         : field.Name is not ("due" or "repeat" or "minutes" or "enabled"))return false;
        }
        return op is "List" or "Save" or "Pause" or "Resume" or "Delete" or "Run";
    }

    private async Task HandleSchedule(CoreWebView2 core,Uri home,JsonElement body,int generation)
    {
        int id=body.GetProperty("requestId").GetInt32();
        var input=body.TryGetProperty("profile",out var profile)?profile:default;
        JsonElement? Field(string k)=>input.TryGetProperty(k,out var v)?v:null;
        var op=input.ValueKind==JsonValueKind.Object&&Field("op") is {ValueKind:JsonValueKind.String} operation?operation.GetString():null;
        if(op==null||!ValidScheduleRequest(body,input,op)){
            core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId=id,ok=false,error="Unknown schedule action."}));
            return;
        }
        if(op=="Run"&&MaintenanceBusy){
            core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId=id,ok=false,error="Wait for maintenance to finish or cancel it in Operations."}));
            return;
        }
        if(updating.Count!=0&&op!="List"){
            core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId=id,ok=false,error="Wait for the current profile change before updating schedules."}));
            return;
        }
        var line=JsonSerializer.Serialize(new {action="Operations",op,enqueued=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),id=Field("id"),version=Field("version"),
            prefix=Field("prefix"),profileRevision=Field("profileRevision"),kind=Field("kind"),pid=Field("pid"),started=Field("started"),
            gameIdentity=Field("gameIdentity"),due=Field("due"),repeat=Field("repeat"),minutes=Field("minutes"),enabled=Field("enabled")});
        await ScheduleExchange(core,home,id,op,line,generation,Field("lanWorkspace")?.GetString());
    }

    private async Task ScheduleExchange(CoreWebView2 core,Uri home,int id,string op,string line,int generation,string? workspace=null)
    {
        bool tick=op=="Tick",canLaunch=tick||op=="Run";
        var area=tick?"Operations · Tick":DesktopTrace.Context("Operations · "+op,id,default);
        var clock=Stopwatch.StartNew();
        bool acquired=false;
        var ui=SynchronizationContext.Current!;
        void Post(string json){
            if(shutdown.IsCancellationRequested || (!tick && page!=generation))return;
            try{
                if(Uri.TryCreate(core.Source,UriKind.Absolute,out var source) &&
                    source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path))core.PostWebMessageAsJson(json);
            }catch(Exception ex){DesktopTrace.Log("WARN",area,"View unavailable during refresh ("+ex.GetType().Name+").");}
        }
        void Progress(string payload){
            DesktopTrace.Log("CONTEXT",area,"A scheduled action was claimed. Checking process ownership before execution.");
            ui.Post(_=>Post("{\"type\":\"operations.progress\",\"item\":"+payload+"}"),null);
        }
        pending++;
        try{
            await gate.WaitAsync(shutdown);
            acquired=true;
            if(!tick && generation!=page)return;
            if((Exiting||PausedForRecovery||MaintenanceHeld||UpdateClosing)&&tick)return;
            if(UpdateClosing||updating.Count!=0&&op!="List")throw new InvalidOperationException();
            if((Exiting||PausedForRecovery||MaintenanceBusy)&&op=="Run")throw new InvalidOperationException();
            if(tick && scheduleReady && nextDue>DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() && clock.ElapsedMilliseconds>500)return;
            if(failed || worker is {HasExited:true})throw new IOException();
            // A browser grant can change while the native worker gate is busy.
            if(workspace!=null&&BrowserTickets?.AllowsSchedule(workspace,op)!=true){
                DesktopTrace.Log("WARN",area,"Browser schedule access expired before dispatch.");
                Post(JsonSerializer.Serialize(new {requestId=id,type="operations.reply",ok=false,error="Refresh browser access and review the schedule again."}));
                return;
            }
            long waited=clock.ElapsedMilliseconds;
            if(op!="List"&&!tick)DesktopTrace.Log("DEBUG",area,"Checking the saved schedule and profile version.");
            var delivery=await Task.Run(async ()=>{
                using var packet=await Exchange(line,Progress);
                var data=packet.RootElement;
                JsonElement? Field(string k)=>data.TryGetProperty(k,out var v)?v:null;
                bool ok=data.GetProperty("ok").GetBoolean();
                var result=Field("result");
                var rows=Field("servers");
                var online=rows?.EnumerateArray().Select(s=>s.GetProperty("prefix").GetString()!).ToArray();
                long? due=Field("nextDue") is {ValueKind:JsonValueKind.Number} value?value.GetInt64():null;
                var outcome=op=="Run"?Field("outcome"):result;
                if(!ok)DesktopTrace.Log("ERROR",area,Field("error")?.GetString()??"Schedule request failed.");
                else if(canLaunch && outcome is {ValueKind:JsonValueKind.Object} item){
                    var status=item.GetProperty("status").GetString();
                    DesktopTrace.Log(status=="Succeeded"?"CONTEXT":"ERROR",area,
                        $"Scheduled {item.GetProperty("kind")} for [{item.GetProperty("prefix")}] ended as {status}. {item.GetProperty("message")}");
                }else if(op=="Run")DesktopTrace.Log("ERROR",area,"Run now returned no confirmed outcome. Check Operations History and server status before retrying.");
                else if(op!="List"&&!tick)DesktopTrace.Log("CONTEXT",area,"Schedule request processed. Check history for execution results.");
                // During the restart delay another profile can prepend history.
                // Keep the worker's exact event on this desktop request only.
                object? replyResult=result;
                if(ok && op=="Run" && result is {ValueKind:JsonValueKind.Object} run)
                    replyResult=new {schedules=run.GetProperty("schedules"),history=run.GetProperty("history"),outcome};
                DesktopTrace.Log("PERF",area,$"Waited {waited} ms for server access. Total request",clock.Elapsed.TotalMilliseconds);
                var json=JsonSerializer.Serialize(new {requestId=tick?(int?)null:id,type=tick?"operations.tick":"operations.reply",
                    ok,servers=rows,logs=Field("logs"),result=replyResult,error=Field("error")});
                return (json,online,due,ok,events:Field("discordEvents")?.Clone()??default);
            },shutdown);
            discord?.RouteEvents(delivery.events);
            if(delivery.ok){nextDue=delivery.due;scheduleReady=true;}
            else if(tick)scheduleReady=false;
            if(delivery.online!=null){
                running.Clear();running.UnionWith(delivery.online);active=running.Count!=0;
            }else if(canLaunch)active=true;
            Post(delivery.json);
        }catch(Exception ex) when(!shutdown.IsCancellationRequested){
            if(tick)scheduleReady=false;
            if(canLaunch && failed)active=true;
            DesktopTrace.Log("ERROR",area,"Schedule request interrupted ("+ex.GetType().Name+"). Inspect history before retrying.",clock.Elapsed.TotalMilliseconds);
            Post(JsonSerializer.Serialize(new {requestId=tick?(int?)null:id,type=tick?"operations.tick":"operations.reply",ok=false,
                error="Check Operations History and server status before retrying. Wait for active file updates to finish."}));
        }catch(OperationCanceledException){}
        finally{
            if(acquired)gate.Release();
            pending--;
        }
    }
}
