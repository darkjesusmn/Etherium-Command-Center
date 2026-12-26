using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    private volatile bool watching;
    internal PerformanceHistory? History { get; set; }
    private string monitorLine = "{\"action\":\"Monitor\"}";
    internal void ApplyAutomation(JsonElement values)
    {
        monitorLine=JsonSerializer.Serialize(new { action="Monitor",settings=new {
            save=values.GetProperty("AutoSaveEnabled").GetBoolean(),
            minutes=values.GetProperty("AutoSaveIntervalMinutes").GetInt32(),
            restart=values.GetProperty("ScheduledRestartEnabled").GetBoolean(),
            hours=values.GetProperty("ScheduledRestartHours").GetDouble()
        }});
    }

    // Called on the existing worker pipe, independent of navigation or tray visibility.
    private void ObserveWorker(JsonElement result)
    {
        History?.Observe(result);
        if(result.TryGetProperty("servers",out var rows)){
            RememberLaunches(rows);
            watching=rows.GetArrayLength()>0||result.TryGetProperty("recoveries",out var pendingRows)&&pendingRows.GetArrayLength()>0;
            DesktopTrace.ObserveProfiles(rows);
        }
        if(!result.TryGetProperty("notices",out var notices))return;
        foreach(var item in notices.EnumerateArray()){
            var level=item.GetProperty("level").GetString()!;
            DesktopTrace.Log(level=="INFO"?"CONTEXT":level,"Server monitor · ["+item.GetProperty("prefix").GetString()+"]",item.GetProperty("text").GetString()!);
        }
    }

    private async Task WatchServers(CoreWebView2 core,Uri home)
    {
        _=WatchObservations(core,home);
        long last=0;
        DesktopTrace.Log("DEBUG","Server monitor","Monitoring is ready. ECC skips checks during recovery, shutdown or a conflicting operation.");
        while(!shutdown.IsCancellationRequested){
            try{await Task.Delay(3000,shutdown);}catch(OperationCanceledException){return;}
            if(failed)return;
            if(!watching||Exiting||PausedForRecovery||MaintenanceHeld||DispatchBusy||
                nextDue<=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()+3000||!gate.Wait(0))continue;
            _=RunMonitor();
        }
        async Task RunMonitor(){
            pending++;
            var timer=Stopwatch.StartNew();
            try{
                var line=monitorLine;
                var packet=await Task.Run(async ()=>{
                    using var doc=await Exchange(line);
                    var r=doc.RootElement;
                    if(!r.TryGetProperty("servers",out var rows))throw new InvalidDataException();
                    var online=rows.EnumerateArray().Select(s=>s.GetProperty("prefix").GetString()!).ToArray();
                    var json=JsonSerializer.Serialize(new {type="monitor.result",servers=rows,
                        logs=r.GetProperty("logs"),recoveries=r.GetProperty("recoveries")});
                    return (online,json,ok:r.GetProperty("ok").GetBoolean(),
                        events:r.TryGetProperty("discordEvents",out var events)?events.Clone():default);
                },shutdown);
                running.Clear();running.UnionWith(packet.online);active=running.Count>0;
                if(!packet.ok)DesktopTrace.Log("ERROR","Server monitor","An unattended check failed. Verify profile settings and server ownership.");
                discord?.RouteEvents(packet.events);
                if(!shutdown.IsCancellationRequested&&Uri.TryCreate(core.Source,UriKind.Absolute,out var source)
                    &&source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path))core.PostWebMessageAsJson(packet.json);
                if(!packet.ok||timer.ElapsedMilliseconds>200||Environment.TickCount64-last>=30000){
                    last=Environment.TickCount64;
                    DesktopTrace.Log("PERF","Server monitor",$"Checked {running.Count} managed servers on the worker",timer.Elapsed.TotalMilliseconds);
                }
            }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){return;}
            catch(Exception ex){
                DesktopTrace.Log("ERROR","Server monitor","Background check interrupted ("+ex.GetType().Name+"). Verify ownership before retrying.",timer.Elapsed.TotalMilliseconds);
                DesktopTrace.Log("PERF","Server monitor","Time until the background check was interrupted",timer.Elapsed.TotalMilliseconds);
            }finally{pending--;gate.Release();}
        }
    }
}
