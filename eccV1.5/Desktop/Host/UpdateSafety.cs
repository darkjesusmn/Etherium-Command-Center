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

    // Status refreshes share the command gate. Give an in-flight read time to
    // release it after admission closes, then repeat every normal safety check.
    // Never wait through a mutation, a queued restart or a recovery decision.
    internal async Task<bool> WaitForUpdateReadAsync(CancellationToken token,string area)
    {
        if(!Exiting || gate.CurrentCount!=0 || Working || active || running.Count!=0 ||
           manualTargets.Count!=0 || LostWorker || PausedForRecovery || detached)return false;
        var wait=System.Diagnostics.Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG",area,"Server Control was reading status during update review.");
        try{
            if(await gate.WaitAsync(1200,token)){
                gate.Release();
                DesktopTrace.Log("CONTEXT",area,"Status read finished. Rechecking all server and update restrictions.");
                return true;
            }else{
                DesktopTrace.Log("CONTEXT",area,"Server Control is still occupied. The idle check must pass before installation.");
                return false;
            }
        }catch(OperationCanceledException){
            DesktopTrace.Log("CONTEXT",area,"The idle check was cancelled while waiting for Server Control.");
            throw;
        }finally{DesktopTrace.Log("PERF",area,"Server Control idle review wait",wait.Elapsed.TotalMilliseconds);}
    }

    internal string? UpdateBlocker()
    {
        if(LostWorker || PausedForRecovery || detached)
            return "Resolve server recovery and confirm Server Control is connected.";
        if(active || running.Count!=0 || watching || observedLaunches.Length!=0 || recoveryKeys.Length!=0)
            return "Check players, stop the servers yourself and resolve pending restarts before updating.";
        if(Working || manualTargets.Count!=0)
            return "Wait for server commands, maintenance or profile changes to finish in Operations.";
        if(hytaleJobs.Count!=0 || stagedUpdates.Count!=0 || toolSlots.CurrentCount!=3)
            return "Wait for game tools and staged server updates to finish.";
        if(discord?.UpdateIdle==false)
            return "Wait for the current Discord request to finish before updating.";
        if(gate.CurrentCount!=1)
            return "Server Control is still checking status. Wait for the refresh to finish and retry.";
        return null;
    }

    private static bool CompleteStatus(JsonElement result)=>
        result.ValueKind==JsonValueKind.Object &&
        result.TryGetProperty("ok",out var ok) && ok.ValueKind==JsonValueKind.True &&
        result.TryGetProperty("servers",out var rows) && rows.ValueKind==JsonValueKind.Array &&
        result.TryGetProperty("recoveries",out var jobs) && jobs.ValueKind==JsonValueKind.Array;

    internal static bool EmptyStatus(JsonElement result)=>CompleteStatus(result) &&
        result.GetProperty("servers").GetArrayLength()==0 && result.GetProperty("recoveries").GetArrayLength()==0;

    internal async Task<bool> ConfirmUpdateIdleAsync(string area="ECC Updates")
    {
        var clock=System.Diagnostics.Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG",area,"Checking the server command gate before requesting fresh status.");
        bool held=false;
        try{
            if(!Exiting || UpdateBlocker()!=null || !(held=gate.Wait(0))){
                DesktopTrace.Log("CONTEXT",area,"Server Control is busy or no longer reserved. ECC skipped the status request.");
                return false;
            }
            var id=Guid.NewGuid().ToString("N");
            using var status=await Task.Run(()=>Exchange(JsonSerializer.Serialize(new {action="Status",syncId=id}),syncId:id),shutdown);
            bool idle=EmptyStatus(status.RootElement);
            if(!idle && !CompleteStatus(status.RootElement))
                DesktopTrace.Log("ERROR",area,"Server Control returned failed or incomplete status. Check Live Logs before updating.");
            DesktopTrace.Log("CONTEXT",area,idle?"No servers or recovery jobs were reported.":
                "Server Control could not confirm that all servers and recovery jobs are stopped.");
            return idle;
        }catch(OperationCanceledException){
            DesktopTrace.Log("CONTEXT",area,"Shutdown interrupted the server status check.");
            throw;
        }finally{
            if(held)gate.Release();
            DesktopTrace.Log("PERF",area,"Server Control idle check",clock.Elapsed.TotalMilliseconds);
        }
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
    private async Task<string?> ExitForUpdateAsync(Action commit,string area,bool lanGateHeld,Func<bool,string?> validateCommit)
    {
        if(updateReview || servers is not {} owner || owner.Exiting)
            return "Finish the current shutdown or update review first.";
        updateReview=owner.Exiting=true;
        bool restoreRecording=false;
        async Task<bool> ViewIsIdle(){
            // The initial cold worker check can queue a periodic refresh while
            // we wait for WebView. Repeat UI validation after any such wait.
            for(int attempt=0;attempt<2;attempt++){
                var safe=await view.CoreWebView2.ExecuteScriptAsync("window.eccSafeToUpdate?.() === true")
                    .WaitAsync(TimeSpan.FromSeconds(5),shutdown.Token);
                if(safe!="true")return false;
                if(attempt!=0 || !await owner.WaitForUpdateReadAsync(shutdown.Token,area))return true;
            }
            return false;
        }
        try{
            await owner.WaitForUpdateReadAsync(shutdown.Token,area);
            if(UpdateBlocker(owner,lanGateHeld) is {} first)return first;
            if(!await owner.ConfirmUpdateIdleAsync(area))
                return "Server Control could not confirm an empty server and restart list. Check Live Logs.";
            if(!await ViewIsIdle())return "Check for active players, unsaved edits or pending jobs and retry when idle.";
            if(UpdateBlocker(owner,lanGateHeld) is {} last)return last;
            if(telemetry is not {} feed)return "Monitoring is unavailable.";
            if(validateCommit(false) is {} expired){
                DesktopTrace.Log("CONTEXT",area,expired);
                return expired;
            }
            // A REC toggle can show idle while the sampler still holds an admitted row.
            restoreRecording=DesktopPreferences.Recording;
            DesktopTrace.Log("CONTEXT",area,"Stopping REC and flushing buffered samples before restart.");
            if(!await feed.StopRecordingForUpdateAsync(shutdown.Token)){
                DesktopTrace.Log("ERROR",area,"REC flush failed or timed out. Update blocked.");
                return "ECC could not confirm REC was saved. Check recording storage and Live Logs.";
            }
            DesktopTrace.Log("CONTEXT",area,"REC stopped and flushed.");
            await owner.WaitForUpdateReadAsync(shutdown.Token,area);
            if(!await owner.ConfirmUpdateIdleAsync(area))
                return "Server Control could not confirm an empty server and restart list after REC stopped.";
            if(!await ViewIsIdle() || !feed.RecordingIdle)return "Activity changed while saving REC. Review and retry.";
            if(UpdateBlocker(owner,lanGateHeld) is {} changed)return changed;


            // No yield between final approval, sealing request channels and recording the handoff.
            if(validateCommit(true) is {} refusal){
                DesktopTrace.Log("CONTEXT",area,refusal);
                return refusal;
            }
            updateClosing=owner.UpdateClosing=true;
            commit();
            exitConfirmed=true;
            RestartRequested=false;
        }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){
            DesktopTrace.Log("CONTEXT",area,"Shutdown cancelled the update review. The installer was not started.");
            return "Shutdown interrupted the update review.";
        }catch(Exception ex){
            DesktopTrace.Log("ERROR",area,"Idle review failed ("+ex.GetType().Name+").");
            return "ECC could not verify a safe shutdown. Review Live Logs and retry.";
        }finally{
            if(!exitConfirmed && restoreRecording){
                DesktopPreferences.Recording=true;
                DesktopTrace.Log("CONTEXT",area,"Restart blocked. REC enabled again.");
            }
            if(!exitConfirmed)updateClosing=owner.UpdateClosing=owner.Exiting=updateReview=false;
        }
        DesktopTrace.Log("CONTEXT",area,"Local idle review passed. Closing ECC for maintenance.");
        // Visible clients poll twice per second. Leave the sealed listener up
        // for two polls while Discord drains, without waiting for remote ACKs.
        var notice=lan==null?Task.CompletedTask:Task.Delay(1100);
        await Task.WhenAll(owner.DrainDiscordAsync(),notice);
        BeginInvoke(new Action(shutdown.Cancel));
        return null;
    }
}
