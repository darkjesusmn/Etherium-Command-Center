using Ecc.Desktop;
using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;

static void Check(bool value,string reason){if(!value)throw new Exception(reason);}
var root=args[0];
var ep=new LanEndpoint("192.168.1.8",58443,["ecc.home.arpa"],true,"abc");
var ip=IPAddress.Parse(ep.Ip);
int binds=0,lookups=0;
void Bind(IPAddress a,int port){Check(ip.Equals(a)&&port==ep.Port,"bind");binds++;}
Task<IPAddress[]> Resolve(string name,CancellationToken token){
    Check(name=="ecc.home.arpa.","absolute DNS");
    lookups++;
    return Task.FromResult(new[]{ip});
}
foreach(var alias in new[]{"www.example.com","bad..home.arpa","-a.home.arpa","*.home.arpa","a.home.arpa."}){
    try{await (ep with {Aliases=[alias]}).CheckAsync(default,false,Bind,Resolve);throw new Exception("invalid alias");}
    catch(InvalidDataException){}
}
foreach(string[] ids in new string[][]{[],["other"],["abc","other"]}){
    LanConsole.Ids=ids;
    Check((await ep.CheckAsync(default,false,Bind,Resolve)).Contains("missing"),"adapter lost");
}
Check(binds==0&&lookups==0,"unexpected probe");
LanConsole.Ids=["abc"];
var next=ep with {Port=59443,Aliases=["next.home.arpa"]};
Check(LanEndpoint.ForDisplay(next,ep).Urls.SequenceEqual(ep.Urls),"pending settings leaked into active addresses");
Check(LanEndpoint.ForDisplay(next,null).Urls.SequenceEqual(next.Urls),"saved settings missing after stop");
Check((await ep.CheckAsync(default,true,Bind,(_,_)=>throw new SocketException((int)SocketError.HostNotFound))).Contains(ep.Urls[0]),"missing numeric fallback");
Check((await ep.CheckAsync(default,true,Bind,(_,_)=>throw new SocketException((int)SocketError.TimedOut))).Contains("timed out"),"DNS timeout classified as missing name");
Check((await ep.CheckAsync(default,false,Bind,Resolve)).Contains("available."),"adapter restored");
Check((await ep.CheckAsync(default,true,Bind,Resolve)).Contains("using this port")&&binds==1,"self conflict");
Check((await ep.CheckAsync(default,false,(_,_)=>throw new SocketException(),Resolve)).Contains("busy")&&lookups==2,"port conflict");
Check((await ep.CheckAsync(default,false,Bind,(_,_)=>Task.FromResult(new[]{ip,IPAddress.Loopback}))).Contains("additional"),"mixed DNS");
Check((await ep.CheckAsync(default,false,Bind,(_,_)=>throw new SocketException())).Contains("did not resolve"),"no DNS");
Check((await ep.CheckAsync(default,false,Bind,(_,_)=>new TaskCompletionSource<IPAddress[]>().Task)).Contains("timed out"),"hung resolver");
using(var cts=new CancellationTokenSource()){
    try{await ep.CheckAsync(cts.Token,false,Bind,(_,ct)=>{cts.Cancel();return Task.FromCanceled<IPAddress[]>(ct);});throw new Exception("cancel");}
    catch(OperationCanceledException){}
}
ep.Save(root);
var path=Path.Combine(root,"Config","LanCertificate.bin");
using var first=ep.Certificate(root,ip,out var commit);
Check(!File.Exists(path),"premature save");
commit();
var original=File.ReadAllBytes(path);
var renamed=ep with {Aliases=["new.home.arpa"]};
using var failed=renamed.Certificate(root,ip,out _);
Check(original.SequenceEqual(File.ReadAllBytes(path)),"failed bind changed certificate");
using var restored=(LanEndpoint.Load(root) with {Port=58444}).Certificate(root,ip,out var reuse);
reuse();
Check(restored.Thumbprint==first.Thumbprint&&original.SequenceEqual(File.ReadAllBytes(path)),"reuse");
using var replacement=renamed.Certificate(root,ip,out var save);
save();
Check(replacement.Thumbprint!=first.Thumbprint&&replacement.MatchesHostname("new.home.arpa")&&!replacement.MatchesHostname("ecc.home.arpa"),"rename");
File.WriteAllBytes(path,[1,2,3]);
using var repaired=renamed.Certificate(root,ip,out var repair);
repair();
using var verified=renamed.Certificate(root,ip,out _);
Check(verified.Thumbprint==repaired.Thumbprint,"repair");
using var key=ECDsa.Create(ECCurve.NamedCurves.nistP256);
var request=new CertificateRequest("CN=ECC LAN",key,HashAlgorithmName.SHA256);
var san=new SubjectAlternativeNameBuilder();
san.AddIpAddress(ip);
san.AddDnsName("new.home.arpa");
request.CertificateExtensions.Add(san.Build());
using var expiring=request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-10),DateTimeOffset.UtcNow.AddDays(2));
var entropy=JsonSerializer.SerializeToUtf8Bytes(new {renamed.Ip,renamed.Aliases});
File.WriteAllBytes(path,ProtectedData.Protect(expiring.Export(X509ContentType.Pfx),entropy,DataProtectionScope.CurrentUser));
using var renewed=renamed.Certificate(root,ip,out var renew);
renew();
Check(renewed.NotAfter>DateTime.Now.AddDays(300),"expiry renewal");
Console.WriteLine("PASS offline endpoint validation, adapter loss and recovery, port and DNS conflicts, cancellation, deferred certificate save, stable restart, rename and repair");
namespace Ecc.Desktop {
    static class LanConsole {
        internal static string[] Ids=["abc"];
        internal static string[] AdapterIds(string ip)=>Ids;
    }
    static class DesktopTrace{internal static void Log(string level,string area,string detail){}}
}
