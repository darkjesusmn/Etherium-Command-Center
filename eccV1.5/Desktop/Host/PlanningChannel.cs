using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    private MaintenancePlan? maintenance;
    private bool scheduling,planningClosed;
    private int historyRequests;
    internal bool MaintenanceBusy=>scheduling||maintenance?.Busy==true;
    // A review must not prevent local inspection and repair, but automatic
    // schedules must stay paused until the operator has reconciled the run.
    internal bool MaintenanceHeld=>scheduling||maintenance?.HoldAutomation==true;

    private MaintenanceReadiness CheckMaintenanceAccess()
    {
        if(planningClosed||Exiting||UpdateClosing||PausedForRecovery||LostWorker)
            return MaintenanceReadiness.Unavailable;
        // A staged update can require a manual stop. Holding the server while
        // waiting for that operation would make both workflows wait forever.
        if(Volatile.Read(ref delayed)!=0||manualTargets.Count!=0||updating.Count!=0||
           stagedUpdates.Count!=0||recoveryKeys.Length!=0)return MaintenanceReadiness.Conflict;
        return DispatchBusy||toolSlots.CurrentCount!=3||hytaleJobs.Count!=0?
            MaintenanceReadiness.Wait:MaintenanceReadiness.Ready;
    }

    private void AttachPlanning(CoreWebView2 core,Uri home)
    {
        maintenanceFeed=json=>{
            if(!shutdown.IsCancellationRequested&&Uri.TryCreate(core.Source,UriKind.Absolute,out var source)&&
                source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path))core.PostWebMessageAsJson(json);
        };
        maintenance??=new MaintenancePlan(dataRoot,MaintenanceAction,access:CheckMaintenanceAccess,inspect:MaintenanceTargets);
        _=WatchMaintenance(maintenance);
    }

    private async Task WatchMaintenance(MaintenancePlan owner)
    {
        try{
            while(!shutdown.IsCancellationRequested&&!planningClosed){
                await Task.Delay(500,shutdown);
                if(planningClosed||scheduling)continue;
                await owner.TickAsync(shutdown);
            }
        }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){}
        catch(Exception ex){
            DesktopTrace.Log("ERROR","Maintenance","Scheduler interrupted ("+ex.GetType().Name+"). Review the plan before continuing.");
        }
    }

    internal static void CheckReview(JsonElement input,MaintenanceTarget[] running)
    {
        const string issue="The running servers have changed. Refresh Operations and review the targets again.";
        var prefix=input.GetProperty("prefix").GetString();
        var selected=running.Where(t=>prefix=="*"||t.Prefix==prefix).ToDictionary(t=>t.Prefix);
        if(!input.TryGetProperty("targets",out var rows)||rows.ValueKind!=JsonValueKind.Array||
           rows.GetArrayLength()==0||rows.GetArrayLength()!=selected.Count)throw new InvalidOperationException(issue);
        foreach(var row in rows.EnumerateArray()){
            if(!selected.Remove(row.GetProperty("prefix").GetString()??"",out var actual)||
               actual.Revision!=row.GetProperty("revision").GetString()||actual.Pid!=row.GetProperty("pid").GetInt32()||
               actual.Started!=row.GetProperty("started").GetInt64())throw new InvalidOperationException(issue);
        }
    }

    private async Task<MaintenanceView?> ChangeMaintenance(string op,JsonElement input,int generation)
    {
        if(maintenance==null||planningClosed)throw new InvalidOperationException("Maintenance is unavailable.");
        MaintenanceTarget[] targets=[];
        if(op!="Schedule")return await maintenance.HandleAsync(op,input,targets,shutdown);
        if(Working||CheckMaintenanceAccess()!=MaintenanceReadiness.Ready)
            throw new InvalidOperationException("Wait for active operations and resolve recovery before scheduling maintenance.");
        scheduling=true;
        try{
            var prefix=input.GetProperty("prefix").GetString()??"";
            targets=await MaintenanceTargets(shutdown,prefix);
            CheckReview(input,targets);
            if(page!=generation||CheckMaintenanceAccess()!=MaintenanceReadiness.Ready)
                throw new InvalidOperationException("Desktop state changed. Review maintenance again.");
            return await maintenance.HandleAsync(op,input,targets,shutdown);
        }finally{scheduling=false;}
    }

    private async Task HandlePlanning(CoreWebView2 core,Uri home,JsonElement body,int generation)
    {
        int id=body.GetProperty("requestId").GetInt32();
        var input=body.GetProperty("profile");
        string op=input.GetProperty("op").GetString()??"";
        bool metrics=op is "History" or "Capacity";
        string area=DesktopTrace.Context(metrics?"Resource planning":"Maintenance",id,default);
        long start=Stopwatch.GetTimestamp();
        string response;
        try{
            if(op!="List")DesktopTrace.Log("DEBUG",area,"Checking the desktop request and its current scope.");
            if(metrics){
                var history=History??throw new InvalidOperationException("Performance history is starting. Refresh in a moment.");
                if(historyRequests>=4)throw new InvalidOperationException("History is busy. Refresh in a moment.");
                historyRequests++;
                try{
                    response=await Task.Run(()=>{
                        var result=ResourcePlanning.Read(history,op,input,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
                        if(result is ResourcePlanning.Estimate {warning:true} estimate){
                            var targets=input.GetProperty("targets");
                            var scope=targets.GetArrayLength()==1?targets[0].GetProperty("prefix").GetString()!:"MULTI";
                            DesktopTrace.LaunchPressure(scope,estimate.headline,targets.GetArrayLength()>1);
                        }
                        return JsonSerializer.Serialize(new {requestId=id,ok=true,result});
                    },shutdown);
                }finally{historyRequests--;}
            }else{
                if(op is not ("Schedule" or "Cancel" or "Recover" or "List"))throw new InvalidDataException();
                var result=await ChangeMaintenance(op,input,generation);
                response=JsonSerializer.Serialize(new {requestId=id,ok=true,result});
            }
            if(op!="List")DesktopTrace.Log("CONTEXT",area,metrics?"Prepared observed data. Missing readings remain unknown.":"Saved the maintenance decision. Check Operations for its status.");
        }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){
            DesktopTrace.Log("CONTEXT",area,metrics?"Shutdown cancelled the history read. No new estimate was displayed.":"Shutdown cancelled the response. Recheck the maintenance plan in Operations after restart.");
            return;
        }
        catch(Exception ex){
            var error=ex is InvalidOperationException&&ex.Source==typeof(ServerChannel).Assembly.GetName().Name?
                ex.Message:"Request unavailable. Refresh the view and check the current profile and operation.";
            DesktopTrace.Log("CONTEXT",area,metrics?"ECC could not prepare a new estimate. Previous readings are unchanged.":"ECC could not confirm the maintenance decision. Check Operations before submitting it again.");
            if(metrics&&ex is InvalidDataException)
                error="Refresh the view in Performance, select the history range and choose each current profile only once.";
            DesktopTrace.Log("ERROR",area,"Desktop request rejected ("+ex.GetType().Name+"). Check saved profiles and the operation state.");
            response=JsonSerializer.Serialize(new{requestId=id,ok=false,error});
        }finally{
            double ms=Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            if(op!="List"||ms>100)DesktopTrace.Log("PERF",area,"Desktop request and validation",ms);
        }
        if(!shutdown.IsCancellationRequested&&generation==page&&Uri.TryCreate(core.Source,UriKind.Absolute,out var source)&&
           source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path))core.PostWebMessageAsJson(response);
    }
}
