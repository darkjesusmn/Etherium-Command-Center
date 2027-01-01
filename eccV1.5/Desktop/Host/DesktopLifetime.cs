using Microsoft.Web.WebView2.Core;
using System.Diagnostics;
using System.Text.Json;

namespace Ecc.Desktop;

// Keep the session lease local. Never reattach to a PID from an earlier run.
internal sealed class DesktopSession : IDisposable
{
    private readonly FileStream lease;
    private readonly string root;
    internal bool Interrupted {get;}
    internal DesktopSession(string root)
    {
        long start=Stopwatch.GetTimestamp();
        DesktopTrace.Log("DEBUG","Startup","Checking for an interrupted session and acquiring exclusive ownership.");
        this.root=root;
        StorageInventory.CheckOwnership(root);
        string dir=Path.Combine(root,"Desktop","Host","Data");
        string file=Path.Combine(dir,"Session.state");
        DiagnosticExports.Check(file);
        Directory.CreateDirectory(dir);
        DiagnosticExports.Check(file);
        try{lease=new FileStream(file,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);}
        catch(IOException ex){throw new IOException("Cannot acquire this desktop session. Restore ECC from the tray or check folder access.",ex);}
        try{
            // Never write through an existing hard link or redirected session handle.
            DiagnosticExports.Verify(lease.SafeFileHandle,file);
            Interrupted=lease.Length!=0;
            lease.WriteByte(1);
            lease.Flush(true);
        }catch{lease.Dispose();throw;}
        DesktopTrace.Log(Interrupted?"WARN":"CONTEXT","Startup",Interrupted?
            "Previous desktop did not confirm a clean exit. Automatic starts paused for review.":"Acquired the desktop session.");
        DesktopTrace.Log("PERF","Startup","Acquired and marked the desktop session",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
    }
    internal void Complete(){
        long start=Stopwatch.GetTimestamp();
        try{
            // A new profile claim must not turn a shutdown receipt into a game write.
            StorageInventory.CheckOwnership(root);
            DiagnosticExports.Verify(lease.SafeFileHandle,lease.Name);
            lease.SetLength(0);lease.Flush(true);
            DesktopTrace.Log("CONTEXT","Shutdown","Recorded a clean desktop shutdown.");
        }catch(Exception ex){
            DesktopTrace.Log("ERROR","Shutdown","Could not confirm the shutdown marker ("+ex.GetType().Name+"). Review recovery on next launch.");
            throw;
        }finally{DesktopTrace.Log("PERF","Shutdown","Updating the session marker",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
    }
    public void Dispose()=>lease.Dispose();
}

internal sealed partial class DesktopWindow
{
    private DesktopSession? session;
    private bool exitConfirmed, interfaceReady;
    internal bool RestartRequested {get;private set;}
    private async void RequestExit()
    {
        if(shutdown.IsCancellationRequested || exitConfirmed || updateReview)return;
        if(!interfaceReady){
            if(servers==null)shutdown.Cancel();
            return;
        }
        CloseAgentBrowser();
        try{
            var accepted=await view.CoreWebView2.ExecuteScriptAsync("typeof window.eccExit==='function' && (window.eccExit(false),true)");
            if(accepted!="true")throw new InvalidOperationException();
        }catch(Exception ex){
            if(shutdown.IsCancellationRequested)return;
            DesktopTrace.Log("ERROR","Shutdown","Could not display the shutdown review ("+ex.GetType().Name+").");
            if(servers!=null && servers.CanLeaveServers && !diagnosticsBusy && !pendingSettings && screenshot==null &&
               MessageBox.Show(this,"The interface is unavailable. Exit ECC without stopping servers? Active games may keep running without management. Already submitted commands cannot be undone. Check processes before resuming recovery on the next launch.",
                 "Emergency exit",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.Yes){
                servers.LeaveServers();
                exitConfirmed=true;
                await servers.DrainDiscordAsync();
                shutdown.Cancel();
                return;
            }
            if(servers==null||!servers.CanLeaveServers||diagnosticsBusy||pendingSettings||screenshot!=null)
                MessageBox.Show(this,"Finish the pending work before closing ECC.","Exit paused");
        }
    }

    private void AttachLifetime(CoreWebView2 core,Uri home,ServerChannel owner,CancellationToken token)
    {
        owner.PausedForRecovery=session?.Interrupted==true;
        core.NavigationStarting+=(_,e)=>{
            if(updateReview){e.Cancel=true;return;}
            if(!exitConfirmed)owner.Exiting=false;
        };
        core.ProcessFailed+=(_,e)=>{
            if(token.IsCancellationRequested)return;
            DesktopTrace.Log("ERROR","Recovery","WebView2 failed ("+e.ProcessFailedKind+"). "+(owner.LostWorker?"Server control is disconnected. Check game processes before restarting ECC.":"Check server status after recovery."));
            if(e.ProcessFailedKind==CoreWebView2ProcessFailedKind.RenderProcessExited){
                owner.PausedForRecovery=true;
                BeginInvoke(new Action(()=>{
                    if(token.IsCancellationRequested)return;
                    try{core.Reload();}catch(Exception){DesktopTrace.Log("ERROR","Recovery","Renderer reload failed.");}
                }));
            }
        };
        core.WebMessageReceived+=async(_,e)=>{
            if(updateReview||token.IsCancellationRequested||!Uri.TryCreate(e.Source,UriKind.Absolute,out var origin)||
                origin.GetLeftPart(UriPartial.Path)!=home.GetLeftPart(UriPartial.Path))return;
            var raw=e.WebMessageAsJson;
            if(raw.Length>2048||!raw.Contains("\"lifetime.request\""))return;
            int requestId=0;
            var timer=Stopwatch.StartNew();
            try{
                using var request=JsonDocument.Parse(raw);
                var body=request.RootElement;
                if(body.GetProperty("type").GetString()!="lifetime.request")return;
                requestId=body.GetProperty("requestId").GetInt32();
                string? error=null;
                string[] unresolved=[];
                var op=body.GetProperty("profile").GetProperty("op").GetString();
                switch(op){
                    case "ExitWithoutStop":
                        if(screenshot!=null||diagnosticsBusy||pendingSettings||!owner.CanLeaveServers){
                            error=owner.MaintenanceBusy?"Check Operations → Maintenance before exiting.":
                                "Exit unavailable while a file is being updated or in the test host.";break;
                        }
                        owner.LeaveServers();
                        exitConfirmed=true;
                        RestartRequested=false;
                        await owner.DrainDiscordAsync();
                        BeginInvoke(new Action(shutdown.Cancel));
                        break;
                    case "State":
                        if(owner.LostWorker)unresolved=await owner.CheckLastProcesses();
                        break;
                    case "Hide":
                        if(TrayAvailable)HideToTray();else error="The Windows notification area is unavailable.";
                        break;
                    case "Recover":
                        if(screenshot==null)RecoverTrayWindow();
                        break;
                    case "Resume":
                        if(owner.LostWorker){error="Reconnect Server Control before resuming automatic actions.";break;}
                        owner.PausedForRecovery=false;
                        DesktopTrace.Log("CONTEXT","Recovery","Operator resumed automatic actions. No previous process was adopted.");
                        break;
                    case "Cancel":owner.Exiting=false;break;
                    case "Prepare":
                        if(owner.Working||diagnosticsBusy||pendingSettings)error="Wait for active operations and saves to finish, then retry.";
                        else owner.Exiting=true;
                        break;
                    case "ExitDisconnected":
                        if(!owner.LostWorker||!owner.Exiting||screenshot!=null){error="Server status changed. Review shutdown again.";break;}
                        unresolved=await owner.CheckLastProcesses();
                        if(unresolved.Length!=0||owner.Working||diagnosticsBusy||pendingSettings||!owner.Exiting){
                            error="Close the remaining games and wait for pending work before retrying.";break;
                        }
                        owner.PausedForRecovery=true;
                        exitConfirmed=true;
                        DesktopTrace.Log("CONTEXT","Shutdown","Operator confirmed manual shutdown after loss of server control. No game was terminated. Recovery review required on next launch.");
                        await owner.DrainDiscordAsync();
                        BeginInvoke(new Action(shutdown.Cancel));
                        break;
                    case "Exit":case "Restart":
                        if(owner.LostWorker){error="Server control disconnected. Review the remaining processes before exiting.";break;}
                        if(!owner.Exiting||owner.Busy||diagnosticsBusy||pendingSettings)error="Server shutdown or a pending change is not confirmed. Review Live Logs and retry.";
                        else if(screenshot!=null)error="Exit is disabled in the test host.";
                        else{
                            exitConfirmed=true;
                            RestartRequested=op=="Restart";
                            DesktopTrace.Log("CONTEXT","Shutdown","Confirmed exit with no managed servers or pending operations.");
                            await owner.DrainDiscordAsync();
                            BeginInvoke(new Action(shutdown.Cancel));
                        }
                        break;
                    default:return;
                }
                var result=new{tray=TrayAvailable,recovery=owner.PausedForRecovery,working=owner.Working,
                    lost=owner.LostWorker,busy=owner.Busy,unresolved};
                core.PostWebMessageAsJson(JsonSerializer.Serialize(new {requestId,result,error,ok=error==null}));
                DesktopTrace.Log(error!=null?"WARN":"DEBUG",DesktopTrace.Context("Desktop lifetime",requestId,default),error??("Processed "+op+"."));
            }catch(Exception ex){
                DesktopTrace.Log("ERROR",DesktopTrace.Context("Desktop lifetime",requestId,default),"Session request failed ("+ex.GetType().Name+").");
            }finally{
                if(requestId!=0)DesktopTrace.Log("PERF",DesktopTrace.Context("Desktop lifetime",requestId,default),"Session action and desktop response",timer.Elapsed.TotalMilliseconds);
            }
        };
    }
}
