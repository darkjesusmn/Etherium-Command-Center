using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DiscordChannel
{
    private int updateRequests;
    internal bool UpdateIdle=>updateRequests==0 && !draining && gate.CurrentCount==1;
}

internal sealed partial class ServerChannel
{
    internal bool UpdateClosing { get; set; }

    internal string? UpdateBlocker()
    {
        if(LostWorker || PausedForRecovery || detached)
            return "Resolve server recovery and confirm Server Control is connected.";
        if(active || running.Count!=0 || watching || observedLaunches.Length!=0 || recoveryKeys.Length!=0)
            return "Check players, stop the servers yourself and resolve pending restarts before updating.";
        if(Working || gate.CurrentCount!=1 || manualTargets.Count!=0 || hytaleJobs.Count!=0 ||
           stagedUpdates.Count!=0 || toolSlots.CurrentCount!=3 || discord?.UpdateIdle==false)
            return "Wait for server commands, game tools, Discord and profile jobs to finish.";
        return null;
    }

    internal static bool EmptyStatus(JsonElement result)=>
        result.TryGetProperty("ok",out var ok) && ok.ValueKind==JsonValueKind.True &&
        result.TryGetProperty("servers",out var rows) && rows.ValueKind==JsonValueKind.Array && rows.GetArrayLength()==0 &&
        result.TryGetProperty("recoveries",out var jobs) && jobs.ValueKind==JsonValueKind.Array && jobs.GetArrayLength()==0;

    internal async Task<bool> ConfirmUpdateIdleAsync()
    {
        if(!Exiting || UpdateBlocker()!=null || !gate.Wait(0))return false;
        try{
            var id=Guid.NewGuid().ToString("N");
            using var status=await Task.Run(()=>Exchange(JsonSerializer.Serialize(new {action="Status",syncId=id}),syncId:id),shutdown);
            return EmptyStatus(status.RootElement);
        }finally{gate.Release();}
    }
}

internal sealed partial class DesktopWindow
{
    private bool updateReview,updateClosing;

    private string? UpdateBlocker(ServerChannel owner,bool lanGateHeld)
    {
        if(!Environment.UserInteractive || SystemInformation.TerminalServerSession || screenshot!=null ||
           session==null || !interfaceReady || exitConfirmed || shutdown.IsCancellationRequested ||
           !Visible || !Enabled || IsDisposed || !owner.Exiting)
            return "Use the local desktop after startup and finish any shutdown review.";
        if((lanGateHeld ? lan==null : lan!=null) || lanGate.CurrentCount!=(lanGateHeld?0:1) || !lanPending.IsEmpty)
            return lanGateHeld?"Browser access changed or a request is pending. Refresh the update view and retry.":
                "Turn off LAN browser access and wait for remote requests to finish.";
        if(telemetry==null)return "Wait for monitoring to finish starting.";
        if(pendingSettings || savingSettings || diagnosticsBusy || profileChannel?.Idle!=true || agentRequests.Count!=0)
            return "Save or discard edits and finish pending profile, AI and diagnostics work.";
        return owner.UpdateBlocker();
    }

    // Enter after desktop or browser Owner confirmation on the UI thread with the updater reserved.
    // No server command other than a fresh, correlated Status is issued here.
    private async Task<string?> ExitForUpdateAsync(Action commit,bool lanGateHeld=false,Func<string?>? validateCommit=null)
    {
        if(updateReview || servers is not {} owner || owner.Exiting)
            return "Finish the current shutdown or update review first.";
        updateReview=owner.Exiting=true;
        bool restoreRecording=false;
        try{
            if(UpdateBlocker(owner,lanGateHeld) is {} first)return first;
            if(!await owner.ConfirmUpdateIdleAsync())
                return "Server Control could not confirm an empty server and restart list. Check Live Logs.";
            var safe=await view.CoreWebView2.ExecuteScriptAsync("window.eccSafeToUpdate?.() === true")
                .WaitAsync(TimeSpan.FromSeconds(5),shutdown.Token);
            if(safe!="true")return "Check for active players, unsaved edits or pending jobs and retry when idle.";
            if(UpdateBlocker(owner,lanGateHeld) is {} last)return last;
            if(telemetry is not {} feed)return "Monitoring is unavailable.";
            // A REC toggle can show idle while the sampler still holds an admitted row.
            restoreRecording=DesktopPreferences.Recording;
            DesktopTrace.Log("CONTEXT","ECC Updates","Stopping REC and flushing buffered samples before restart.");
            if(!await feed.StopRecordingForUpdateAsync(shutdown.Token)){
                DesktopTrace.Log("ERROR","ECC Updates","REC flush failed or timed out. Update blocked.");
                return "ECC could not confirm REC was saved. Check recording storage and Live Logs.";
            }
            DesktopTrace.Log("CONTEXT","ECC Updates","REC stopped and flushed.");
            if(!await owner.ConfirmUpdateIdleAsync())
                return "Server Control could not confirm an empty server and restart list after REC stopped.";
            safe=await view.CoreWebView2.ExecuteScriptAsync("window.eccSafeToUpdate?.() === true")
                .WaitAsync(TimeSpan.FromSeconds(5),shutdown.Token);
            if(safe!="true" || !feed.RecordingIdle)return "Activity changed while saving REC. Review and retry.";
            if(UpdateBlocker(owner,lanGateHeld) is {} changed)return changed;


            // No yield between final approval, sealing request channels and recording the handoff.
            if(validateCommit?.Invoke() is {} refusal){
                DesktopTrace.Log("CONTEXT","ECC Updates",refusal);
                return refusal;
            }
            updateClosing=owner.UpdateClosing=true;
            commit();
            exitConfirmed=true;
            RestartRequested=false;
        }catch(Exception ex){
            DesktopTrace.Log("ERROR","ECC Updates","Idle review failed ("+ex.GetType().Name+").");
            return "ECC could not verify a safe shutdown. Review Live Logs and retry.";
        }finally{
            if(!exitConfirmed && restoreRecording){
                DesktopPreferences.Recording=true;
                DesktopTrace.Log("CONTEXT","ECC Updates","Restart blocked. REC enabled again.");
            }
            if(!exitConfirmed)updateClosing=owner.UpdateClosing=owner.Exiting=updateReview=false;
        }
        DesktopTrace.Log("CONTEXT","ECC Updates","Local idle review passed. Closing ECC for maintenance.");
        await owner.DrainDiscordAsync();
        BeginInvoke(new Action(shutdown.Cancel));
        return null;
    }
}
