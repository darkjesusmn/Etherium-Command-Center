# Isolated protocol fixture. No listener, credentials, worker, game or network.
$ErrorActionPreference='Stop'
$phone=Get-Content -LiteralPath "$PSScriptRoot/Host/LanPhone.cs" -Raw
$records=(Get-Content -LiteralPath "$PSScriptRoot/Host/MaintenancePlan.cs" -Raw).Split('namespace Ecc.Desktop;')[1].Split('internal sealed record MaintenanceView')[0]
Add-Type -IgnoreWarnings -WarningAction SilentlyContinue -TypeDefinition (@"
#nullable enable
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
$phone
$records
"@ + @'
internal record LanGrant(string Username,string Device,string Role);
internal enum MaintenanceReadiness {Ready}
internal static class DesktopTrace {internal static void Log(string a,string b,string c,double d=0){}}
internal sealed partial class ServerChannel {
    bool MaintenanceHeld,Exiting,PausedForRecovery,UpdateClosing,LostWorker,planningClosed;
    string[] recoveryKeys=[];
    List<string> stagedUpdates=[];
    int pending=1,stops,installs;
    CancellationToken shutdown;
    bool changed,failed,session=true;
    bool InUse(string key)=>false;
    MaintenanceReadiness CheckMaintenanceAccess()=>MaintenanceReadiness.Ready;
    string revision=new('A',64);
    MaintenanceTarget MaintenanceIdentity(JsonElement row)=>new("PZ",revision,row.GetProperty("pid").GetInt32(),4);
    Task<JsonElement> MaintenanceRequest(object request,CancellationToken token,Action<JsonElement>? observe=null,Action? beforeDispatch=null){
        beforeDispatch?.Invoke();
        var args=JsonSerializer.SerializeToElement(request);
        if(args.GetProperty("action").GetString()=="Stop"){
            if(!args.GetProperty("requireEmpty").GetBoolean()||args.GetProperty("emptyObserved").GetInt64()<=0||
               !args.GetProperty("requiredGame").ValueEquals("ProjectZomboid"))throw new Exception();
            stops++;
        }
        observe?.Invoke(JsonSerializer.SerializeToElement(new{result=new{pending=false}}));
        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        return Task.FromResult(JsonSerializer.SerializeToElement(new[]{new{knownGame="ProjectZomboid",prefix="PZ",pid=changed?2:1,
            players=0,rosterComplete=true,playersObserved=now,playersUntil=now+10000}}));
    }
    Task MaintenanceHytale(MaintenanceStep step,bool install,string area,CancellationToken token){
        if(!install||step.Prefix!="HY"||step.Revision!=revision)throw new Exception();
        installs++;
        if(failed)throw new Exception();
        return Task.CompletedTask;
    }
    internal async Task CheckFixture(){
        var owner=new LanGrant("Owner","A","Owner");
        async Task<JsonElement> Call(string op,object args,string key="PZ",LanGrant? actor=null)=>
            JsonSerializer.SerializeToElement(await LanPhone(key,op,JsonSerializer.SerializeToElement(args),actor??owner,()=>session,shutdown));
        async Task Refused(Func<Task<JsonElement>> fn){
            try{await fn();}catch(InvalidOperationException){return;}
            throw new Exception("Should be refused");
        }
        object empty=new{mode="empty",revision};
        await Refused(()=>Call("review",empty,"PZ",owner with{Role="Operator"}));
        async Task<string> Review()=> (await Call("review",empty)).GetProperty("id").GetString()!;
        var expired=await Review();
        var id=await Review();
        await Refused(()=>Call("approve",new{id=expired}));
        await Refused(()=>Call("approve",new{id},"PZ",owner with{Device="B"}));
        session=false;
        await Refused(()=>Call("approve",new{id}));
        session=true;
        await Call("cancel",new{id});
        await Refused(()=>Call("approve",new{id}));
        id=await Review();changed=true;
        await Call("approve",new{id});
        if(stops!=0)throw new Exception("Changed launch stopped");
        changed=false;id=await Review();
        await Call("approve",new{id});
        await Refused(()=>Call("approve",new{id}));
        if(stops!=1)throw new Exception("Stop count");
        foreach(var (count,complete,at,until) in new[]{(1,true,20000,40000),(0,false,20000,40000),(0,true,5000,40000),(0,true,20000,20000),(0,true,20001,40000)}){
            if(PhoneEmptyRoster(JsonSerializer.SerializeToElement(new{players=count,rosterComplete=complete,playersObserved=at,playersUntil=until}),1,20000,out _))
                throw new Exception("Unsafe empty roster");
        }
        foreach(var fail in new[]{true,false}){
            failed=fail;
            id=(await Call("review",new{mode="update",revision},"HY")).GetProperty("id").GetString()!;
            await Call("approve",new{id},"HY");
            await Refused(()=>Call("approve",new{id},"HY"));
            if(!(await Call("result",new{},"HY")).GetProperty("state").ValueEquals(fail?"unconfirmed":"confirmed"))throw new Exception("Update result");
        }
        if(installs!=2)throw new Exception("Update count");
    }
}
public static class PhoneFixture {public static void Run()=>new ServerChannel().CheckFixture().GetAwaiter().GetResult();}
'@)
[Ecc.Desktop.PhoneFixture]::Run()
'PASS LAN owner review, replay, session, cancellation, pinned roster, failed update and reviewed retry'
