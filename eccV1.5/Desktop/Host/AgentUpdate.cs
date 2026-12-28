using Scope=Ecc.Desktop.AgentDelegation.Scope;
namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    // Desktop thread only. The profile is resolved by both workers. Neither
    // an install path nor a package URL can be selected by the caller.
    private sealed record UpdateReview(Scope Owner,string Revision,string Id,long Created,string DownloaderHash);
    private const string ChangedDownloader="The Hytale downloader changed after approval. No update started. Request a new review.";
    private readonly TimeProvider updateClock=TimeProvider.System;
    private readonly HashSet<Guid> updateRequests=[];
    private readonly Queue<long> updateAttempts=[];
    private Scope? updateGrant;
    private UpdateReview? updateReview;
    private CancellationTokenSource? updateCall;
    private bool installingUpdate;

    private static string UpdateArea(Scope owner)=>$"Agent Hytale update · {owner.User}/{owner.Agent}/{owner.Role} [{owner.Profile}]";
    private void RevokeUpdate(){
        if(updateGrant!=null)DesktopTrace.Log("CONTEXT",UpdateArea(updateGrant),"Update access revoked. "+updateReview?.Id);
        updateGrant=null;
        updateReview=null;
        updateCall?.Cancel();
    }

    internal async Task<object> AgentUpdate(string agent,string prefix,string op,string id,string revision)
    {
        if(updateGrant is not {Role:"Administrator"} scope||!ReferenceEquals(scope,delegated)||
            scope.Agent!=agent||scope.Profile!=prefix){
            DesktopTrace.Log("ERROR","Agent Hytale update","No matching Administrator update grant.");
            throw new InvalidDataException("Grant Administrator update access to the selected Hytale profile.");
        }
        var area=UpdateArea(scope);
        var start=updateClock.GetTimestamp();
        var review=updateReview;
        var preview=op=="PreviewUpdate";
        bool ownsCall=false;
        bool Expired()=>review!=null&&updateClock.GetElapsedTime(review.Created)>=TimeSpan.FromSeconds(60);
        void Check(bool dispatch=false){
            if(!ReferenceEquals(scope,updateGrant)||!ReferenceEquals(delegated,scope)||shutdown.IsCancellationRequested||
                updateCall?.IsCancellationRequested==true||MaintenanceHeld||InUse(prefix)||
                (dispatch?pending!=1||planningClosed||recoveryKeys.Length!=0||stagedUpdates.Count!=0||UpdateClosing:
                    CheckMaintenanceAccess()!=MaintenanceReadiness.Ready)||
                !preview&&(review==null||!ReferenceEquals(review,updateReview)||Expired()))
                throw new InvalidOperationException();
            Require(delegation.Read(scope));
        }
        DesktopTrace.Log("DEBUG",area,"Checking owner, offline status and update authorization.");
        try{
            if(!preview&&(review==null||!ReferenceEquals(scope,review.Owner)||review.Id!=id))throw new InvalidOperationException();
            if(op=="CancelUpdate"){
                updateReview=null;
                updateCall?.Cancel();
                DesktopTrace.Log("CONTEXT",area,"Owner requested cancellation. "+review!.Id);
                return new{status=installingUpdate?"cancelling":"cancelled",prefix};
            }
            if(!preview&&op!="ApproveUpdate"||analyzing||updateCall!=null)throw new InvalidOperationException();
            if(preview){
                Check();
                if(review!=null&&!Expired()||revision.Length!=64||!revision.All(char.IsAsciiHexDigitUpper)||
                    !Guid.TryParseExact(id,"N",out var key)||key==Guid.Empty||updateRequests.Count>=256)
                    throw new InvalidOperationException();
                while(updateAttempts.TryPeek(out var at)&&updateClock.GetElapsedTime(at)>=TimeSpan.FromMinutes(1))
                    updateAttempts.Dequeue();
                if(updateAttempts.Count>=5||!updateRequests.Add(key))throw new InvalidOperationException();
                updateAttempts.Enqueue(start);
                updateReview=null;
            }else{
                revision=review!.Revision;
                DesktopTrace.Log("CONTEXT",area,"Owner approved offline install and verification. "+review.Id);
            }
            using var call=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            updateCall=call;
            ownsCall=true;
            Check();
            var step=new MaintenanceStep(prefix,revision,"Update",0,false,false,true,false,0,0);
            await MaintenanceRequest(new{action="Preflight",prefix,profileRevision=revision,requiredGame="Hytale"},
                call.Token,beforeDispatch:()=>Check(true));
            Check();
            if(preview){
                var hash=await MaintenanceHytale(step,false,area,call.Token,"");
                Check();
                if(hash is not {Length:64}||!hash.All(char.IsAsciiHexDigitUpper))throw new InvalidDataException("Review the installed Hytale downloader again.");
                updateReview=new(scope,revision,Guid.NewGuid().ToString("N"),updateClock.GetTimestamp(),hash);
                DesktopTrace.Log("CONTEXT",area,"Reviewed offline Hytale installation. "+updateReview.Id);
                return new{status="pending",id=updateReview.Id,prefix,expiresInSeconds=60,
                    message="Install the Hytale server package, back up replaced files and verify the installation. The server stays stopped."};
            }
            installingUpdate=true;
            await MaintenanceHytale(step,true,area,call.Token,review!.DownloaderHash);
            DesktopTrace.Log("CONTEXT",area,"Installation verified. No start requested. "+review!.Id);
            return new{status="confirmed",prefix};
        }catch(InvalidDataException ex) when(ex.Message==ChangedDownloader){
            DesktopTrace.Log("ERROR",area,ChangedDownloader);
            throw;
        }catch(Exception){
            DesktopTrace.Log("ERROR",area,"Offline update refused or unconfirmed. "+review?.Id);
            throw new InvalidDataException("Update unconfirmed. Inspect server files, login and recovery status before a fresh preview and approval.");
        }finally{
            if(ownsCall){
                if(!preview)updateReview=null;
                updateCall=null;
                installingUpdate=false;
            }
            DesktopTrace.Log("PERF",area,"Offline update request",updateClock.GetElapsedTime(start).TotalMilliseconds);
        }
    }
}
