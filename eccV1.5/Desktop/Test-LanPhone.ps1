# Isolated protocol fixture. Synthetic LAN accounts only. No listener, worker, game or network.
$ErrorActionPreference='Stop'
$phone=Get-Content -LiteralPath "$PSScriptRoot/Host/LanPhone.cs" -Raw
$accounts=(Get-Content -LiteralPath "$PSScriptRoot/Host/LanAccounts.cs" -Raw).Split('namespace Ecc.Desktop;')[1]
$records=(Get-Content -LiteralPath "$PSScriptRoot/Host/MaintenancePlan.cs" -Raw).Split('namespace Ecc.Desktop;')[1].Split('internal sealed record MaintenanceView')[0]
Add-Type -IgnoreWarnings -WarningAction SilentlyContinue -TypeDefinition (@"
#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
$phone
$accounts
$records
"@ + @'
internal enum MaintenanceReadiness {Ready}
internal static class DesktopTrace {internal static void Log(string a,string b,string c,double d=0){}}
internal sealed partial class ServerChannel {
    bool MaintenanceHeld,Exiting,PausedForRecovery,UpdateClosing,LostWorker,planningClosed;
    string[] recoveryKeys=[];
    List<string> stagedUpdates=[];
    int pending=1,stops,installs;
    CancellationToken shutdown;
    bool changed,failed,occupied;
    Action? afterCheck;
    int occupiedPolls;
    bool InUse(string key)=>false;
    MaintenanceReadiness CheckMaintenanceAccess()=>MaintenanceReadiness.Ready;
    string revision=new('A',64);
    MaintenanceTarget MaintenanceIdentity(JsonElement row)=>new("PZ",revision,row.GetProperty("pid").GetInt32(),4);
    Task<JsonElement> MaintenanceRequest(object request,CancellationToken token,Action<JsonElement>? observe=null,Action? beforeDispatch=null){
        beforeDispatch?.Invoke();
        var args=JsonSerializer.SerializeToElement(request);
        if(occupied&&args.GetProperty("action").ValueEquals("Players"))occupiedPolls++;
        if(args.GetProperty("action").GetString()=="Stop"){
            if(!args.GetProperty("requireEmpty").GetBoolean()||args.GetProperty("emptyObserved").GetInt64()<=0||
               !args.GetProperty("requiredGame").ValueEquals("ProjectZomboid"))throw new Exception();
            stops++;
        }
        observe?.Invoke(JsonSerializer.SerializeToElement(new{result=new{pending=false}}));
        if(args.GetProperty("action").GetString() is "Players" or "Preflight")afterCheck?.Invoke();
        long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        return Task.FromResult(JsonSerializer.SerializeToElement(new[]{new{knownGame="ProjectZomboid",prefix="PZ",pid=changed?2:1,
            players=occupied?1:0,rosterComplete=true,playersObserved=now,playersUntil=now+10000}}));
    }
    Task MaintenanceHytale(MaintenanceStep step,bool install,string area,CancellationToken token){
        if(!install||step.Prefix!="HY"||step.Revision!=revision)throw new Exception();
        installs++;
        if(failed)throw new Exception();
        return Task.CompletedTask;
    }
    internal async Task CheckFixture(string root){
        var store=new LanAccounts(root);
        string password=Guid.NewGuid().ToString("N");
        store.Manage(JsonSerializer.SerializeToElement(new{op="Create",username="host",role="Owner",password}));
        string SignIn()=>store.Login("host",password,false,"phone-fixture")??throw new Exception("Login failed");
        string token=SignIn();
        var owner=store.Resolve(token)!;
        void Revoke()=>store.Manage(JsonSerializer.SerializeToElement(new{op="Revoke",username="host",device=owner.Device}));
        async Task<JsonElement> Call(string op,object args,string key="PZ",LanGrant? actor=null,string? credential=null){
            var grant=actor??owner;
            var session=credential??token;
            return JsonSerializer.SerializeToElement(await LanPhone(key,op,JsonSerializer.SerializeToElement(args),grant,
                ()=>store.IsOwnerSession(session,grant),shutdown));
        }
        async Task Refused(Func<Task<JsonElement>> fn){
            try{await fn();}catch(InvalidOperationException){return;}
            throw new Exception("Should be refused");
        }
        object empty=new{mode="empty",revision};
        foreach(var role in new[]{"Viewer","Observer","Moderator","Operator","Administrator","Assistant","Autonomous"})
            await Refused(()=>Call("review",empty,"PZ",owner with{Role=role}));
        await Refused(()=>Call("review",new{mode="empty",revision=new string('B',64)}));
        await Refused(()=>Call("review",new{mode="command",revision}));
        async Task<string> Review()=> (await Call("review",empty)).GetProperty("id").GetString()!;
        var expired=await Review();
        var id=await Review();
        await Refused(()=>Call("approve",new{id=expired}));
        var other=SignIn();
        var otherOwner=store.Resolve(other)!;
        await Refused(()=>Call("approve",new{id},"PZ",otherOwner,other));
        await Refused(()=>Call("approve",new{id},"PZ",owner,other));
        await Refused(()=>Call("approve",new{id},"PZ",owner with{Role="Administrator"}));
        Revoke();
        if(store.Resolve(token)!=null||!store.IsOwnerSession(other,otherOwner))throw new Exception("Device revocation scope");
        await Refused(()=>Call("approve",new{id}));
        (token,owner)=(other,otherOwner);
        id=await Review();
        await Call("cancel",new{id});
        await Refused(()=>Call("approve",new{id}));
        id=await Review();changed=true;
        await Call("approve",new{id});
        if(stops!=0)throw new Exception("Changed launch stopped");
        changed=false;occupied=true;id=await Review();
        if(!(await Call("approve",new{id})).GetProperty("state").ValueEquals("waiting")||occupiedPolls!=1)
            throw new Exception("Occupied server did not wait");
        await Call("cancel",new{id});
        occupied=false;
        // Cross a real retry interval after the last player leaves. A cancelled
        // request must neither poll again nor send a stop after waking up.
        await Task.Delay(4250);
        if(stops!=0||occupiedPolls!=1||!(await Call("result",new{})).GetProperty("state").ValueEquals("cancelled"))
            throw new Exception("Cancelled last-player stop was replayed");
        await Refused(()=>Call("approve",new{id}));
        // Revoke an approved device after the worker checks the roster or
        // package target, immediately before a stop or install could start.
        foreach(var mode in new[]{"empty","update"}){
            var prefix=mode=="empty"?"PZ":"HY";
            id=(await Call("review",new{mode,revision},prefix)).GetProperty("id").GetString()!;
            afterCheck=Revoke;
            var result=await Call("approve",new{id},prefix);
            afterCheck=null;
            if(store.Resolve(token)!=null||stops!=0||installs!=0||!result.GetProperty("state").ValueEquals("unconfirmed"))
                throw new Exception("Revocation during "+mode);
            token=SignIn();
            owner=store.Resolve(token)!;
        }
        id=await Review();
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
public static class PhoneFixture {public static void Run(string root)=>new ServerChannel().CheckFixture(root).GetAwaiter().GetResult();}
'@)
$root=Join-Path $PSScriptRoot ("Host/obj/phaseH/phone/"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $root | Out-Null
try {
    [Ecc.Desktop.PhoneFixture]::Run($root)
} finally {
    [IO.File]::Delete((Join-Path $root 'Config/LanAccounts.json'))
    if(Test-Path -LiteralPath "$root/Config"){[IO.Directory]::Delete("$root/Config")}
    [IO.Directory]::Delete($root)
}
'PASS LAN owner review, roles, replay, session binding, device revocation before stop/install, cancellation, pinned roster, failed update and reviewed retry'
