# Run in a fresh pwsh process. No workers, game processes, Discord requests or existing profiles.
$ErrorActionPreference='Stop'
$source=Get-Content -LiteralPath "$PSScriptRoot/Host/MaintenanceAdapter.cs" -Raw
$records=Get-Content -LiteralPath "$PSScriptRoot/Host/MaintenancePlan.cs" -Raw
$records=$records.Split('namespace Ecc.Desktop;')[1].Split('internal sealed record MaintenanceView')[0]
$adapter=$source.Split('internal sealed partial class DiscordChannel')[0]
$diagnostics=(Get-Content -LiteralPath "$PSScriptRoot/Host/DiagnosticExports.cs" -Raw).Split('namespace Ecc.Desktop;')[1]
Add-Type -IgnoreWarnings -WarningAction SilentlyContinue -TypeDefinition (@"
#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;
using System.Runtime.InteropServices;
using System.Text;
$adapter
$records
$diagnostics
"@ + @"
internal static class DesktopTrace {public static void Log(string label,string area,string text,double ms=0){}}
internal class DiscordChannel {
    public void RouteEvents(JsonElement events){}
    public Task MaintenanceEmbed(MaintenanceStep step,string text,CancellationToken token)=>throw new Exception("Unexpected Discord send");
}
internal sealed partial class ServerChannel {
    readonly SemaphoreSlim gate=new(1),toolSlots=new(1);
    readonly HashSet<string> running=new(),updating=new(),manualTargets=new();
    bool active,LostWorker,Exiting,PausedForRecovery;
    bool InUse(string key)=>running.Contains(key);
    int pending;
    DiscordChannel? discord;
    Task<string> RunTool(bool a,bool b,string c,string d,int e,string f,IProgress<string> g)=>throw new Exception("Unexpected game tool");
    string revision=new('A',64);
    List<string> actions=[];
    bool ready,expired,failed,stuck;
    Task<JsonDocument> Exchange(string line){
        using var doc=JsonDocument.Parse(line);
        string action=doc.RootElement.GetProperty("action").GetString()!;
        actions.Add(action);
        object[] servers=action=="Preflight"||action=="Stop"&&!stuck?[]:[new {prefix="A",pid=3,started=4L,online=true,gamePids=new[]{3},profileRevision=revision,joinable=ready,readyExpired=expired}];
        return Task.FromResult(JsonSerializer.SerializeToDocument(new {servers,logs=new object[0],recoveries=new object[0],ok=!failed,error="SECRET_BACKEND_ERROR"}));
    }
    public static async Task Verify(){
        var channel=new ServerChannel();
        var plan=new MaintenanceStep("A",channel.revision,"Preflight",5,false,true,false,false,3,4);
        async Task Check(string kind,bool expected,MaintenanceStep? other=null){
            var result=await channel.MaintenanceAction((other??plan) with {Kind=kind},default);
            if(result.Ok!=expected||result.Message.Contains("SECRET")||channel.pending!=0||channel.gate.CurrentCount!=1)
                throw new Exception(kind+" "+result.Message);
        }
        await Check("Preflight",true);
        await Check("Notice",false,plan with {Pid=42});
        await Check("Notice",false,plan with {Started=42});
        await Check("Notice",false,plan with {Revision=new('B',64)});
        if(channel.actions.Contains("Send"))throw new Exception("Replaced target received a notice");
        await Check("Notice",true);
        await Check("Save",true);
        if(channel.actions.Count(a=>a=="Send")!=1)throw new Exception("Extra command dispatched");
        channel.stuck=true;
        await Check("Stop",false);
        channel.stuck=false;
        await Check("Stop",true);
        await Check("Verify",true);
        var launch=await channel.MaintenanceAction(plan with {Kind="Start",Pid=1,Started=2},default);
        if(!launch.Ok||launch.Pid!=3||launch.Started!=4)throw new Exception("Launch identity");
        channel.expired=true;
        await Check("Joinable",false);
        channel.expired=false;
        channel.ready=true;
        await Check("Joinable",true);
        channel.failed=true;
        await Check("Save",false);
    }
}
public class AdapterFixture {
    public static void Test()=>ServerChannel.Verify().GetAwaiter().GetResult();
    public static void Verify(string json,bool cancelled=false)=>
        ServerChannel.VerifyMaintenanceBackup(JsonSerializer.Deserialize<JsonElement>(json),new CancellationToken(cancelled));
}
"@)
[Ecc.Desktop.AdapterFixture]::Test()
foreach($file in 'ServerBridge.ps1','GameToolsBridge.ps1','DiscordTemplates.ps1','ServerMessages.ps1','../Modules/ServerManager.psm1'){
    $parseErrors=$null
    $ast=[Management.Automation.Language.Parser]::ParseFile((Resolve-Path "$PSScriptRoot/$file"),[ref]$null,[ref]$parseErrors)
    if($parseErrors){throw $parseErrors[0]}
    foreach($fn in $ast.FindAll({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $n.Name -in 'Get-MaintenanceBackupFolder','Confirm-MaintenanceBackup','Assert-MaintenanceStep','Update-MaintenanceReadiness',
            'Stop-GameServer','Invoke-SafeShutdown','Assert-MaintenanceTransport','Assert-DesktopListener','_ExecuteStop','_ExecuteSave',
            'Test-DesktopReadyLine','Update-DesktopDiscordReadiness','Local','Confirm-MaintenanceInstall'},$true)){
        . ([scriptblock]::Create($fn.Extent.Text))
    }
}
. "$PSScriptRoot/LocalGuards.ps1"
function ExpectRefusal([scriptblock]$work,[string]$message){
    try{& $work}catch{if($_.Exception.Message -like $message){return};throw}
    throw "Missing refusal for $message"
}
$work=[IO.Directory]::CreateDirectory("$PSScriptRoot/Host/obj").FullName
$fixture=[IO.Directory]::CreateDirectory((Join-Path $work ('ecc-h04-'+[guid]::NewGuid().ToString('N')))).FullName
try{
    $sample=@{KnownGame='Hytale';FolderPath=$fixture;BackupDir='backup';StopMethod='stdin';StdinStopCommand='stop';SaveMethod='stdin';StdinSaveCommand='backup';SaveWaitSeconds=0}
    $folder=[IO.Directory]::CreateDirectory("$fixture/backup").FullName
    $since=[datetime]::UtcNow.AddMinutes(-1)
    ExpectRefusal {Confirm-MaintenanceBackup $sample $since} '*No new game backup*'
    [IO.File]::WriteAllText("$fixture/world.txt",'data')
    Compress-Archive -LiteralPath "$fixture/world.txt" -DestinationPath "$folder/world.zip"
    $candidate=Confirm-MaintenanceBackup $sample $since | ConvertTo-Json -Compress
    [Ecc.Desktop.AdapterFixture]::Verify($candidate)
    ExpectRefusal {[Ecc.Desktop.AdapterFixture]::Verify($candidate,$true)} '*canceled*'
    Expand-Archive -LiteralPath "$folder/world.zip" -DestinationPath "$fixture/restored"
    if((Get-FileHash -LiteralPath "$fixture/restored/world.txt").Hash -ne (Get-FileHash -LiteralPath "$fixture/world.txt").Hash){throw 'Fixture restore differed'}
    $data=[IO.File]::ReadAllBytes("$folder/world.zip")
    $central=[BitConverter]::ToInt32($data,$data.Length-6)
    if([BitConverter]::ToUInt32($data,$central) -ne 0x02014b50){throw 'Unexpected fixture ZIP'}
    $data[$central+16]=$data[$central+16] -bxor 1
    [IO.File]::WriteAllBytes("$folder/world.zip",$data)
    $corrupt=Confirm-MaintenanceBackup $sample $since | ConvertTo-Json -Compress
    ExpectRefusal {[Ecc.Desktop.AdapterFixture]::Verify($corrupt)} '*CRC32*'
    [IO.File]::SetLastWriteTimeUtc("$folder/world.zip",$since.AddHours(-1))
    ExpectRefusal {Confirm-MaintenanceBackup $sample $since} '*No new game backup*'
    $zip=[IO.Compression.ZipFile]::Open("$folder/unsafe.zip",'Create')
    try{$stream=$zip.CreateEntry('../world.txt').Open();try{$stream.WriteByte(1)}finally{$stream.Dispose()}}finally{$zip.Dispose()}
    $unsafe=Confirm-MaintenanceBackup $sample $since | ConvertTo-Json -Compress
    ExpectRefusal {[Ecc.Desktop.AdapterFixture]::Verify($unsafe)} '*invalid*'
    [IO.File]::WriteAllText("$fixture/HytaleServer.jar",'fixture')
    [IO.File]::WriteAllText("$fixture/Assets.zip",'fixture')
    $receipt=@{Version='fixture';JarSha256=(Get-FileHash -LiteralPath "$fixture/HytaleServer.jar").Hash}
    [IO.File]::WriteAllText("$fixture/.ecc-hytale-installed.json",($receipt|ConvertTo-Json -Compress))
    Confirm-MaintenanceInstall $fixture
    [IO.File]::WriteAllText("$fixture/HytaleServer.jar",'changed')
    ExpectRefusal {Confirm-MaintenanceInstall $fixture} '*server verification failed*'
    [IO.File]::WriteAllText("$fixture/Assets.zip",'')
    ExpectRefusal {Confirm-MaintenanceInstall $fixture} '*asset verification failed*'
    function LoadProfile {return $sample}
    $gamePids=@(3)
    function Snapshot {return @{prefix='A';pid=3;started=4;profileRevision='R';online=$true;gamePids=$gamePids}}
    function AssertCommandOwner {}
    $nativeOwner=[pscustomobject]@{StandardInput=[object]::new();Members=@(@{Pid=3;StartedUtc=4})}
    Add-Member -InputObject $nativeOwner -MemberType ScriptMethod -Name Snapshot -Value {return $this.Members}
    $jobs=@{'A:Server'=@{Owner=$nativeOwner}}
    $script:State=@{StdinHandles=@{A=$nativeOwner.StandardInput};PriorityLaunchJobs=$jobs}
    $script:listenerPid=3
    function Get-NetTCPConnection {return @{OwningProcess=$script:listenerPid}}
    $request=@{prefix='A';pid=3;started=4;profileRevision='R';backup=$true}
    Assert-MaintenanceStep $request
    $request.started=5
    ExpectRefusal {Assert-MaintenanceStep $request} '*process or profile changed*'
    $request.started=4
    $gamePids=@()
    ExpectRefusal {Assert-MaintenanceStep $request} '*Game process not verified*'
    $gamePids=@(3)
    $sample.StopMethod='processKill'
    ExpectRefusal {Assert-MaintenanceStep $request} '*graceful stop*'
    $sample.StopMethod='stdin'
    $sample.KnownGame='Palworld'
    $sample.SaveMethod='rest'
    $sample.StopMethod='processKill'
    $request.backup=$false
    $sample.EccDesktop=@{protocol='Disabled'}
    ExpectRefusal {Assert-MaintenanceStep $request} '*Palworld requires REST*'
    $sample.EccDesktop.protocol='REST'
    $sample.RestHost='192.0.2.1'
    ExpectRefusal {Assert-MaintenanceStep $request} '*local command address*'
    $sample.RestHost='127.0.0.1'
    $script:listenerPid=999
    ExpectRefusal {Assert-MaintenanceStep $request} '*another process*'
    $script:listenerPid=3
    Assert-MaintenanceStep $request
    $script:rosterProbes=0
    function Get-DesktopPlayers {$script:rosterProbes++}
    $entry=@{Pid=3;StartTime=[datetimeoffset]::FromUnixTimeMilliseconds(4);DesktopRevision='R';DesktopReadyDeadline=[datetime]::UtcNow.AddMinutes(1)}
    $script:State=@{Profiles=@{A=$sample};RunningServers=@{A=$entry}}
    $request.pid=9
    Update-MaintenanceReadiness $request
    if($script:rosterProbes){throw 'Wrong process probed'}
    $request.pid=3
    Update-MaintenanceReadiness $request
    Update-MaintenanceReadiness $request
    if($script:rosterProbes -ne 1){throw 'Palworld readiness call missing or repeated too early'}
    $entry.DesktopReadyReported=$entry.DesktopReadyConfirmed=$true
    $entry.MaintenanceRosterDue=$entry.DesktopReadyDeadline=[datetime]::UtcNow.AddMinutes(-1)
    $entry.DesktopRoster=@{Until=[datetime]::UtcNow.AddSeconds(-1)}
    Update-MaintenanceReadiness $request
    if($script:rosterProbes -ne 2){throw 'Expired Palworld joinability skipped revalidation'}
    function Add-DesktopDiscordNotice {}
    $signals=@{
        Minecraft='[Server thread/INFO]: Done (0.01s)! For help, type "help"'
        ProjectZomboid='*** SERVER STARTED ***'
        Valheim='Game server connected'
        SPT='Server has started, happy playing!'
        '7DaysToDie'='INF StartGame done'
        Satisfactory='Server startup time elapsed and saving/level loading is done. WorldTimeSeconds=0.5'
    }
    $now=[datetime]::UtcNow
    foreach($game in @($signals.Keys)+@('Palworld','Hytale')){
        $sample.KnownGame=$game
        $row=@{prefix='A';pid=3;online=$true}
        $packet=@{servers=@($row)}
        $entry=@{Pid=3;StartTime=$now.AddSeconds(-1);DesktopReadyDeadline=$now.AddMinutes(1)}
        $script:State.RunningServers.A=$entry
        Update-DesktopDiscordReadiness $packet $now
        if($entry.DesktopReadyConfirmed){throw "PID alone credited for $game"}
        if($game -eq 'Hytale'){$row.login=@{joinable=$true}}
        elseif($game -eq 'Palworld'){
            $entry.DesktopRoster=@{Observed=$now.AddMinutes(-1);Until=$now.AddSeconds(30)}
            Update-DesktopDiscordReadiness $packet $now
            if($entry.DesktopReadyConfirmed){throw 'Stale roster credited'}
            $entry.DesktopRoster.Observed=$now
        }else{
            if(Test-DesktopReadyLine $game ('chat '+$signals[$game])){throw "Chat credited for $game"}
            $entry.DesktopReadyEvidence=Test-DesktopReadyLine $game $signals[$game]
        }
        Update-DesktopDiscordReadiness $packet $now
        if(!$entry.DesktopReadyConfirmed){throw "Missing readiness signal for $game"}
        $entry.DesktopReadyReported=$entry.DesktopReadyConfirmed=$false
        Update-DesktopDiscordReadiness $packet $now.AddMinutes(2)
        if(!$entry.DesktopReadyReported -or $entry.DesktopReadyConfirmed){throw "Timeout credited for $game"}
    }
    $sample.KnownGame='Hytale'
    $sample.StopMethod=$sample.SaveMethod='stdin'
    if(!('Ecc.Diagnostics' -as [type])){
        Add-Type 'namespace Ecc {public static class Diagnostics {public static int Begin(string a,string b,object c)=>0;public static void Profile(string key){} public static void Error(int a,string b,string c){} public static void End(int a){} public static void ResultObject(int a,object b){}}}'
    }
    $script:State=@{RunningServers=@{A=@{Pid=3;StopProcessIdentities=@();DesktopRoleView=@{Games=$nativeOwner.Members}}};ShutdownFlags=@{}
        StdinHandles=@{A=$nativeOwner.StandardInput};PriorityLaunchJobs=$jobs;DesktopTrackLaunch=$true
        DesktopMaintenanceCheck={param($key,$profile) Assert-MaintenanceTransport $key $profile}}
    function _GetProfile {return $sample}
    function Get-ServerStatus {return @{Running=$true;Pid=3}}
    function _GetIsolatedGame {return $false}
    function _Log {}
    function _GameLog {}
    function Set-ServerRuntimeState {}
    function Test-EccDesktopShutdownTarget {return $true}
    function _CoalesceStr {return $args[0]}
    $lifecycleGate=[object]::new()
    function _GetServerLifecycleGate {return $lifecycleGate}
    function _GetNativeServerStatus {return @{Running=$true;RunningKnown=!$uncertain}}
    function _GetNativeStopIdentities {return $nativeOwner.Members}
    function _TestProcessIdentityAlive {return $true}
    function New-EccMinecraftPauseGuard {}
    function _StopProcessIdentities {throw 'Unexpected force stop'}
    function Send-ServerStdin {
        param($Prefix,$Command,[switch]$OwnedOnly)
        if(!$OwnedOnly){throw 'Unowned stdin attempted'}
        if($Command -eq 'backup'){$script:saveCount++;return $saveOk}
        if($Command -ne 'stop'){throw 'Unexpected stdin command'}
        $script:stopCount++
        return !$rejectStop
    }
    function Wait-EccGracefulExit {
        if($timeout){throw 'Shutdown still pending after fixture timeout'}
        $nativeOwner.Members=@()
    }
    function Stop-EccPriorityLaunchJob {}
    function _StopCapturedOutput {}
    function _ClearPendingAutoRestart {}
    function _ClearPendingScheduledRestart {}
    function _ClearServerSessionCaches {}
    function _ShouldSuppressDiscordLifecycleWebhook {return $true}
    function _ClearDiscordCommandContext {}
    $script:saveCount=$script:stopCount=0
    $saveOk=$false
    ExpectRefusal {Stop-GameServer -Prefix A -Maintenance} '*save request failed*'
    if($script:saveCount -ne 1 -or $script:stopCount){throw 'Stop after failed save'}
    $saveOk=$true
    $uncertain=$true
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample -Maintenance} '*became uncertain*'
    $uncertain=$false
    $sample.KnownGame='Palworld'
    $sample.StopMethod='processKill'
    $sample.SaveMethod='rest'
    $timeout=$true
    $restOk=$false
    $script:posts=0
    function Invoke-PalworldRestRequest {
        param($RestHost,$Port,$Password,$Profile,[switch]$DesktopLocal,[switch]$ReturnMeta,$Method,$Endpoint,$Body)
        if(!$DesktopLocal -or !$ReturnMeta -or $RestHost -ne '127.0.0.1' -or $Port -ne 8212 -or $Method -ne 'POST' -or
           $Endpoint -ne '/v1/api/shutdown' -or $Body.waittime -ne 1){throw 'Incorrect Palworld shutdown request'}
        $script:posts++
        return @{Success=$restOk;Status=200}
    }
    $script:listenerPid=999
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample -Maintenance} '*another process*'
    if($script:posts){throw 'REST dispatched to wrong owner'}
    $script:listenerPid=3
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample -Maintenance} '*not acknowledged*'
    $restOk=$true
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample -Maintenance} '*fixture timeout*'
    if($script:posts -ne 2 -or !$script:State.RunningServers.A -or $script:stopCount){throw 'Palworld repeated, downgraded or released a failed stop'}
    $sample.KnownGame='Satisfactory'
    $sample.StopMethod=$sample.SaveMethod='SatisfactoryApi'
    function Invoke-SatisfactoryApiRequest {
        param([Alias('Host')]$Address,$Port,$Token,$Function,$Data,[switch]$DesktopLocal)
        if(!$DesktopLocal -or $Address -ne '127.0.0.1' -or $Port -ne 7777){throw 'Expected owned local Satisfactory API'}
        return @{Success=($Function -eq 'SaveGame' -and $Data.SaveName -eq 'ecc_autosave')}
    }
    if(!(_ExecuteSave -Prefix A -Profile $sample -Maintenance)){throw 'Satisfactory save unconfirmed'}
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample -Maintenance} '*API shutdown not confirmed*'
    $timeout=$false
    $sample.KnownGame='Hytale'
    $sample.SaveMethod='stdin'
    $sample.StopMethod='processKill'
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample} '*requires an owned console stop*'
    $sample.StopMethod='stdin'
    $sample.SaveMethod='none'
    ExpectRefusal {Stop-GameServer -Prefix A} '*requires owned console backup*'
    $sample.SaveMethod='stdin'
    $saveOk=$false
    ExpectRefusal {Stop-GameServer -Prefix A} '*Hytale save request failed*'
    if($script:saveCount -ne 2 -or $script:stopCount){throw 'Hytale continued after failed backup'}
    $saveOk=$true
    $timeout=$true
    ExpectRefusal {Stop-GameServer -Prefix A} '*fixture timeout*'
    if($script:saveCount -ne 3 -or $script:stopCount -ne 1 -or !$script:State.RunningServers.A){throw 'Hytale stop repeated or ownership lost on timeout'}
    $timeout=$false
    $rejectStop=$true
    ExpectRefusal {_ExecuteStop -Prefix A -Profile $sample} '*Stop delivery was not confirmed*'
    if($script:stopCount -ne 2 -or !$script:State.RunningServers.A){throw 'Hytale stop retried or ownership lost on failed delivery'}
    $rejectStop=$false
    'PASS Hytale manual stop uses owned backup and stop, with no force fallback on timeout or failed save'
    if(!(Stop-GameServer -Prefix A -Maintenance) -or $script:saveCount -ne 4 -or $script:stopCount -ne 3){throw 'Expected one save and one stop'}
    'PASS H04 isolated adapter, stale identity, safe shutdown, REST rejection/timeout, Satisfactory API, 8 readiness signals, Hytale receipt, ZIP CRC, traversal, cancellation and synthetic restore'
}finally{
    if((Split-Path $fixture -Leaf) -match '^ecc-h04-[a-f0-9]{32}$' -and (Split-Path $fixture) -eq $work){
        Remove-Item -LiteralPath $fixture -Force -Recurse
    }
}
