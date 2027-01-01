$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ("Host\obj\lan-accounts-"+[guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $test | Out-Null
Copy-Item "$PSScriptRoot\Host\LanAccounts.cs" $test
@'
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework><OutputType>Exe</OutputType>
    <Nullable>enable</Nullable><ImplicitUsings>enable</ImplicitUsings>
    <NuGetAudit>false</NuGetAudit><RestoreSources>$(MSBuildProjectDirectory)</RestoreSources>
  </PropertyGroup>
</Project>
'@ | Set-Content "$test\Fixture.csproj"
@'
using System.Text.Json;
using Ecc.Desktop;

var root=args[0];
var store=new LanAccounts(root);
var file=Path.Combine(root,"Config","LanAccounts.json");
var password="fixture-password";
string[] profiles=["ABC"];
JsonElement Apply(object data)=>JsonSerializer.SerializeToElement(store.Manage(JsonSerializer.SerializeToElement(data)));
void Reject(object data){
    try{Apply(data);}
    catch(LanAccountException){return;}
    throw new Exception("Unexpected success");
}
void Check(bool ok,string label){if(!ok)throw new Exception(label);}
string Sign(string name,bool remember=true)=>store.Login(name,password,remember,"device")??throw new Exception("login");
Check(!store.HasOwner,"first run");
Reject(new {op="Create",username="user",role="Operator",password});
Apply(new {op="Create",username="host",role="Owner",password});
Reject(new {op="Create",username="HOST",role="Owner",password});
Reject(new {op="Edit",username="host",disabled=true});
Reject(new {op="Remove",username="host"});
foreach(var username in new[]{"one","two"})Apply(new {op="Create",username,role="Observer",password,profiles});
Reject(new {op="Bulk",usernames=new[]{"host","one"},role="Operator"});
Reject(new {op="Bulk",usernames=new[]{"one","missing"},role="Operator"});
Check(store.Login("one","invalid-passphrase",true,"device")==null,"password");
var remembered=Sign("ONE");
var temp=Sign("one",false);
var owner=Sign("host");
var observer=store.Resolve(remembered)!;
Check(observer.Allows("status","ABC")&&!observer.Allows("stop","ABC")&&!observer.Allows("status","XYZ"),"observer");
Check(store.StillAllowed(owner,"restart","XYZ")&&!store.StillAllowed(owner,"delete","ABC"),"owner");
var disk=File.ReadAllText(file);
var view=Apply(new {op="List"}).GetRawText();
Check(!disk.Contains(password)&&!disk.Contains(remembered)&&!disk.Contains(store.Resolve(temp)!.Device)&&
      !view.Contains("Hash")&&!view.Contains(password)&&!view.Contains(remembered),"secret exclusion");
store.Stop();
Check(store.Resolve(temp)==null&&store.Resolve(remembered)!=null,"stop");
store=new LanAccounts(root);
Check(store.Resolve(remembered)!=null&&store.Resolve(temp)==null,"reopen");
Apply(new {op="Revoke",username="one",device=observer.Device});
Check(store.Resolve(remembered)==null&&store.Resolve(owner)!=null,"single revoke");
DesktopTrace.OnVerified=()=>Apply(new {op="Edit",username="two",role="Moderator"});
Check(store.Login("two",password,true,"device")==null,"role change during sign-in");
DesktopTrace.OnVerified=null;
var before=Sign("two");
Check(!store.StillAllowed(before,"start","ABC")&&store.StillAllowed(before,"status","ABC"),"moderator");
Check(new LanGrant("admin","Administrator",profiles,"device").Allows("start","ABC"),"administrator");
Apply(new {op="Bulk",usernames=new[]{"one","two"},role="Operator"});
Check(!store.StillAllowed(before,"stop","ABC")&&store.Resolve(before)==null,"bulk revoke");
var opToken=Sign("two");
Check(store.StillAllowed(opToken,"stop","ABC")&&!store.StillAllowed(opToken,"start","XYZ"),"operator");
Apply(new {op="Edit",username="two",disabled=true});
Check(store.Resolve(opToken)==null&&store.Login("two",password,true,"device")==null,"disable");
var one=Sign("one");
Apply(new {op="Reset",username="one",password="different-password"});
Check(store.Resolve(one)==null&&store.Login("one",password,true,"device")==null,"reset");
var other=Sign("host",false);
Apply(new {op="Revoke",username="host",device=""});
Check(store.Resolve(owner)==null&&store.Resolve(other)==null,"revoke all");
var final=Sign("host");
store.Logout(final);
Check(new LanAccounts(root).Resolve(final)==null,"logout persisted");
JsonElement Remote(string token,object data)=>JsonSerializer.SerializeToElement(store.ManageRemote(token,JsonSerializer.SerializeToElement(data)));
void Denied(string token,object data){
    try{Remote(token,data);}
    catch(LanAccountException){return;}
    throw new Exception("Remote permission bypass");
}
Apply(new {op="Create",username="admin",role="Administrator",profiles,manageUsers=true,password,actions=new[]{"status","logs","start"}});
var admin=Sign("admin");
Denied(final,new {op="List"});
Denied(admin,new {op="Edit",username="admin",role="Owner"});
Denied(admin,new {op="Reset",username="host",password});
Denied(admin,new {op="Defaults",role="Administrator",manageUsers=true});
Denied(admin,new {op="Defaults",role="Viewer"});
Denied(admin,new {op="Defaults",profiles=new[]{"XYZ"}});
Remote(admin,new {op="Defaults",role="Operator",profiles,actions=new[]{"status","start"},avatar="fox",theme="dark",compact=true});
store=new LanAccounts(root);
Remote(admin,new {op="Create",username="junior",password});
var junior=Sign("junior");
var juniorGrant=store.Resolve(junior)!;
Check(juniorGrant is {Avatar:"fox",Theme:"dark",Compact:true,Tv:false}&&juniorGrant.Allows("start","ABC")&&
    !juniorGrant.Allows("logs","ABC")&&!juniorGrant.Allows("start","XYZ")&&!store.StillAllowed(junior,"restart","ABC"),"defaults");
Denied(junior,new {op="List"});
Denied(admin,new {op="Edit",username="junior",role="Owner"});
Denied(admin,new {op="Edit",username="junior",actions=new[]{"restart"}});
Denied(admin,new {op="Bulk",usernames=new[]{"junior","one"},role="Observer"});
var preview=Remote(admin,new {op="Bulk",usernames=new[]{"junior"},role="Observer",preview=true});
Check(preview.GetProperty("users").GetArrayLength()==1&&preview.GetProperty("users")[0].GetProperty("role").GetString()=="Observer"&&
    store.StillAllowed(junior,"start","ABC"),"filtered preview without side effects");
Remote(junior,new {op="Preferences",username="host",role="Owner",theme="light",avatar="moon"});
Check(store.Resolve(junior) is {Theme:"light",Avatar:"moon",CanManage:false},"self preferences");
Denied(junior,new {op="Preferences",avatar="../file"});
var second=Sign("junior");
Check(Remote(junior,new {op="Me"}).GetProperty("devices").GetArrayLength()==2,"my devices");
Denied(junior,new {op="Forget",device=juniorGrant.Device});
Remote(junior,new {op="Forget",device=store.Resolve(second)!.Device});
Check(new LanAccounts(root).Resolve(second)==null,"forget persisted");
Remote(admin,new {op="Bulk",usernames=new[]{"junior"},role="Observer"});
Check(store.Resolve(junior)==null,"delegated revocation");
Apply(new {op="Edit",username="junior",role="Viewer",libraries=new[]{"shows"}});
var viewer=Sign("junior");
Check(store.Resolve(viewer) is {Tv:true,Ecc:false,CanManage:false,Avatar:"moon"}&&!store.StillAllowed(viewer,"status","ABC"),"viewer");
Denied(admin,new {op="Remove",username="junior"});
Apply(new {op="Edit",username="junior",role="Operator",profiles,tv=true});
Check(store.Resolve(viewer)==null&&store.Resolve(Sign("junior")) is {Tv:true,Ecc:true},"dual");
var assigned=new[]{"ABC","XYZ"};
var limits=new {xyz=new[]{"status"}};
Reject(new {op="Edit",username="junior",overrides=limits});
Reject(new {op="Edit",username="junior",overrides=new {ABC=new[]{"start"}}});
Reject(new {op="Edit",username="admin",overrides=new {ABC=new[]{"status","restart"}}});
Apply(new {op="Edit",username="admin",profiles=assigned,overrides=limits});
Apply(new {op="Edit",username="junior",profiles=assigned,tv=false,actions=new[]{"status","start"},overrides=limits});
admin=Sign("admin");
junior=Sign("junior");
store=new LanAccounts(root);
Check(store.Resolve(junior)!.Allows("start","ABC")&&!store.Resolve(junior)!.Allows("start","xYz")&&
    store.StillAllowed(junior,"status","XYZ")&&!store.StillAllowed(junior,"start","XYZ"),"server reductions persisted");
Denied(admin,new {op="Edit",username="junior",overrides=new {}});
Denied(admin,new {op="Defaults",profiles=assigned,overrides=new {}});
Remote(admin,new {op="Defaults",profiles=assigned,overrides=limits});
Reject(new {op="Bulk",usernames=new[]{"junior"},profiles=new[]{"ABC","XYZ","NEW"}});
var narrowed=Remote(admin,new {op="Bulk",usernames=new[]{"junior"},profiles=new[]{"XYZ"}});
Check(narrowed.GetProperty("users")[0].GetProperty("overrides").GetProperty("XYZ").GetArrayLength()==1&&
    !store.StillAllowed(Sign("junior"),"start","XYZ"),"bulk retained reductions");
DesktopTrace.OnVerified=()=>Apply(new {op="Revoke",username="admin"});
Denied(admin,new {op="Create",username="race",password});
DesktopTrace.OnVerified=null;
var expired=Sign("host");
var json=System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(file))!;
json[0]!["Devices"]![0]!["Expires"]=DateTimeOffset.UtcNow.AddDays(-1);
File.WriteAllText(file,json.ToJsonString());
Check(new LanAccounts(root).Resolve(expired)==null,"expired");
File.WriteAllText(file,"{");
store=new LanAccounts(root);
Reject(new {op="Create",username="new",role="Owner",password});
Check(File.ReadAllText(file)=="{","corrupt store preserved");
Console.WriteLine("LAN accounts PASS");
namespace Ecc.Desktop {
    static class DesktopTrace {
        internal static Action? OnVerified;
        internal static void Log(string level,string area,string detail,double? ms=null){
            if(detail is "Password verification" or "Password derivation")OnVerified?.Invoke();
        }
    }
}
'@ | Set-Content "$test\Program.cs"
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    dotnet run --project "$test\Fixture.csproj" -- "$test\Fixture"
    if($LASTEXITCODE){throw "LAN accounts fixture failed at $test"}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
