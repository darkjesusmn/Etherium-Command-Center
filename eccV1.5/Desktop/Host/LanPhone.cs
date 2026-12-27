using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    // The UI thread owns reviews and receipts. No browser-supplied PID, worker
    // verb, file path or command crosses into maintenance.
    private sealed class PhoneJob(string user,string device,string mode,MaintenanceTarget target)
    {
        internal readonly string User=user,Device=device,Mode=mode,Id=Guid.NewGuid().ToString("N");
        internal readonly MaintenanceTarget Target=target;
        internal readonly long Created=Stopwatch.GetTimestamp();
        internal string State="review";
        internal string Message=mode=="update"?
            "Install and verify the Hytale server package while offline. The server stays stopped.":
            $"Stop Project Zomboid PID {target.Pid} gracefully when the roster is confirmed empty, including if already empty. Expires after one hour.";
        internal object View()=>new{state=State,message=Message,id=Id,mode=Mode};
    }
    private readonly Dictionary<string,PhoneJob> phoneJobs=new();
    private bool PhoneReady()=>!MaintenanceHeld&&CheckMaintenanceAccess()==MaintenanceReadiness.Ready;
    internal async Task<object> LanPhone(string prefix,string op,JsonElement args,LanGrant grant,Func<bool> active,CancellationToken cancel)
    {
        void Require(bool condition){
            cancel.ThrowIfCancellationRequested();
            if(!condition||!active())throw new InvalidOperationException();
        }
        Require(grant.Role=="Owner"&&Regex.IsMatch(prefix,@"\A[A-Z0-9_-]{1,32}\z"));
        phoneJobs.TryGetValue(prefix,out var previous);
        if(previous?.State=="review"&&Stopwatch.GetElapsedTime(previous.Created)>=TimeSpan.FromMinutes(1)){
            previous.State="expired";previous.Message="Review expired. No action taken.";
        }
        if(op=="review"){
            var mode=args.GetProperty("mode").GetString();
            var revision=args.GetProperty("revision").GetString()??"";
            Require(mode is "empty" or "update"&&Regex.IsMatch(revision,@"\A[A-F0-9]{64}\z")&&PhoneReady()&&
                previous?.State is not ("waiting" or "running"));
            var target=new MaintenanceTarget(prefix,revision,0,0);
            if(mode=="empty"){
                var rows=await MaintenanceRequest(new{action="Status"},cancel);
                var row=rows.EnumerateArray().Single(r=>r.GetProperty("prefix").GetString()==prefix);
                target=MaintenanceIdentity(row);
                Require(row.GetProperty("knownGame").ValueEquals("ProjectZomboid")&&target.Revision==revision);
            }else{
                await MaintenanceRequest(new{action="Preflight",prefix,profileRevision=revision,requiredGame="Hytale"},cancel);
                Require(!InUse(prefix));
            }
            Require(PhoneReady()&&previous==phoneJobs.GetValueOrDefault(prefix)&&previous?.State is not ("waiting" or "running"));
            var review=new PhoneJob(grant.Username,grant.Device,mode!,target);
            phoneJobs[prefix]=review;
            DesktopTrace.Log("DEBUG","LAN maintenance",$"{review.User} device {review.Device} reviewed {mode} for {prefix}.");
            return review.View();
        }
        if(previous==null||previous.User!=grant.Username||previous.Device!=grant.Device){
            if(op=="result")return new{state="none",message="No request on this device."};
            throw new InvalidOperationException();
        }
        if(op=="result")return previous.View();
        Require(args.GetProperty("id").ValueEquals(previous.Id));
        if(op=="cancel"){
            Require(previous.State is "review" or "waiting");
            previous.State="cancelled";previous.Message="Cancelled before dispatch.";
            DesktopTrace.Log("CONTEXT","LAN maintenance",$"{previous.User} cancelled {previous.Mode} for {prefix}.");
        }else{
            Require(op=="approve"&&previous.State=="review"&&PhoneReady());
            previous.State="waiting";previous.Message="Checking current server state.";
            _=RunPhoneJob(previous,active);
        }
        return previous.View();
    }

    private async Task RunPhoneJob(PhoneJob job,Func<bool> active)
    {
        var (prefix,revision,pid,started)=job.Target;
        var area=$"LAN maintenance · {job.User} device {job.Device} · {job.Mode} [{prefix}]";
        long begin=Stopwatch.GetTimestamp();
        bool Waiting()=>job.State=="waiting"&&active()&&!shutdown.IsCancellationRequested&&
            Stopwatch.GetElapsedTime(begin)<TimeSpan.FromHours(1);
        void Check(){
            if(!Waiting()||MaintenanceHeld||Exiting||PausedForRecovery||UpdateClosing||LostWorker||planningClosed||
                recoveryKeys.Length>0||stagedUpdates.Count>0||pending!=1)throw new InvalidOperationException();
        }
        try{
            DesktopTrace.Log("CONTEXT",area,"Owner approved the reviewed operation.");
            if(job.Mode=="update"){
                await MaintenanceRequest(new{action="Preflight",prefix,profileRevision=revision,requiredGame="Hytale"},shutdown,beforeDispatch:Check);
                if(!Waiting()||!PhoneReady()||InUse(prefix))throw new InvalidOperationException();
                job.State="running";job.Message="Updating Hytale. Installation remains unconfirmed.";
                await MaintenanceHytale(new(prefix,revision,"Update",0,false,false,true,false,0,0),true,area,shutdown);
                job.Message="Hytale installation verified. Startup and joinability were not tested.";
            }else{
                job.Message="Waiting for a confirmed empty roster.";
                while(true){
                    if(!Waiting())throw new InvalidOperationException();
                    if(!PhoneReady()){
                        await Task.Delay(2000,shutdown);
                        continue;
                    }
                    bool complete=false;
                    var rows=await MaintenanceRequest(new{action="Players",prefix,profileRevision=revision,pid,started},shutdown,
                        observe:packet=>complete=packet.TryGetProperty("result",out var result)&&
                            result.ValueKind==JsonValueKind.Object&&result.TryGetProperty("pending",out var value)&&value.ValueKind==JsonValueKind.False,
                        beforeDispatch:Check);
                    var row=rows.EnumerateArray().Single(r=>r.GetProperty("prefix").GetString()==prefix);
                    if(MaintenanceIdentity(row)!=job.Target||!row.GetProperty("knownGame").ValueEquals("ProjectZomboid"))
                        throw new InvalidOperationException();
                    if(complete&&PhoneEmptyRoster(row,started,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),out var observed)){
                        await MaintenanceRequest(new{action="Stop",kind="Stop",prefix,profileRevision=revision,pid,started,
                            maintenance=true,requiredGame="ProjectZomboid",requireEmpty=true,emptyObserved=observed},shutdown,beforeDispatch:()=>{
                            Check();
                            job.State="running";job.Message="Graceful shutdown requested. Checking exit.";
                        });
                        if(InUse(prefix))throw new InvalidOperationException();
                        job.Message="Project Zomboid exit confirmed.";
                        break;
                    }
                    await Task.Delay(4000,shutdown);
                }
            }
            job.State="confirmed";
            DesktopTrace.Log("CONTEXT",area,job.Message);
        }catch(Exception ex){
            if(job.State=="cancelled")return;
            job.State="unconfirmed";
            job.Message=job.Mode=="update"?
                "Update unconfirmed. Keep Hytale stopped. Verify files and downloader login, inspect desktop recovery backups and logs, then review a new request only after resolving the failure.":
                "Shutdown unconfirmed. Check the current launch, roster, session and server logs before retrying.";
            DesktopTrace.Log("ERROR",area,job.Message+" ("+ex.GetType().Name+").");
        }finally{DesktopTrace.Log("PERF",area,"Owner request",Stopwatch.GetElapsedTime(begin).TotalMilliseconds);}
    }

    internal static bool PhoneEmptyRoster(JsonElement row,long started,long now,out long observed)
    {
        observed=0;
        return row.TryGetProperty("rosterComplete",out var complete)&&complete.ValueKind==JsonValueKind.True&&
            row.GetProperty("players").GetInt32()==0&&row.GetProperty("playersObserved").TryGetInt64(out observed)&&
            observed>=started&&observed<=now&&observed>now-15000&&row.GetProperty("playersUntil").GetInt64()>now;
    }
}
