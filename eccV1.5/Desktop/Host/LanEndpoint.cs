using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed record LanEndpoint(string Ip,int Port,string[] Aliases,bool AutoStart,string Adapter="")
{
    internal static LanEndpoint Default=>new("",58443,[],false);
    public string[] Urls=>string.IsNullOrEmpty(Ip)?[]:new[]{Ip}.Concat(Aliases).Select(name=>"https://"+name+":"+Port).ToArray();
    internal LanEndpoint Validate(){
        if(Ip==null||Ip!=""&&(!IPAddress.TryParse(Ip,out var parsed)||parsed.AddressFamily!=AddressFamily.InterNetwork||parsed.ToString()!=Ip)||
            Adapter==null||Adapter.Length>256||Port<1024||Port>65535||Aliases==null||Aliases.Length>6||
            Aliases.Any(a=>a==null||a.Length>120||!(a.EndsWith(".home.arpa",StringComparison.Ordinal)||
                a.EndsWith(".local",StringComparison.Ordinal)&&a.IndexOf('.')==a.Length-6&&a!="localhost.local")||
                a.Split('.').Any(part=>part.Length is 0 or >63||part[0]=='-'||part[^1]=='-'||
                    !part.All(c=>char.IsAsciiLetterLower(c)||char.IsAsciiDigit(c)||c=='-')))||
            Aliases.Distinct().Count()!=Aliases.Length)
            throw new InvalidDataException("Check the port and unique .home.arpa or single-label .local names.");
        return this;
    }
    private string? SelectedAdapter(){
        try{return Ip!=""&&LanConsole.AdapterIds(Ip) is [var id]&&id.Length>0&&(Adapter==""||Adapter==id)?id:null;}
        catch(NetworkInformationException){return null;}
    }
    internal bool IsAvailable()=>SelectedAdapter()!=null;
    internal sealed record NameCheck(string name,string state);
    internal sealed record Diagnosis(string ip,int port,long checkedMs,string state,bool bound,NameCheck[] aliases);
    internal sealed record AddressCheck(string message,Diagnosis diagnosis);

    // Preserve the browser save check and its existing admission messages.
    // Only the explicit desktop check requests a full per-alias result.
    internal Task<string> CheckAsync(CancellationToken token)=>CheckAsync(token,false);
    internal async Task<string> CheckAsync(CancellationToken token,bool alreadyBound)=>
        (await DiagnoseAsync(token,alreadyBound).ConfigureAwait(false)).message;
    internal async Task<string> CheckAsync(CancellationToken token,bool alreadyBound,Action<IPAddress,int> bind,
        Func<string,CancellationToken,Task<IPAddress[]>> resolve)=>
        (await DiagnoseAsync(token,alreadyBound,bind,resolve).ConfigureAwait(false)).message;
    internal Task<AddressCheck> DiagnoseAsync(CancellationToken token,bool alreadyBound,Func<string,string>? publication=null)=>
        DiagnoseAsync(token,alreadyBound,static (address,port)=>{
            using var socket=new Socket(AddressFamily.InterNetwork,SocketType.Stream,ProtocolType.Tcp){ExclusiveAddressUse=true};
            socket.Bind(new IPEndPoint(address,port));
        },static (name,ct)=>Dns.GetHostAddressesAsync(name,ct),publication);
    internal async Task<AddressCheck> DiagnoseAsync(CancellationToken token,bool alreadyBound,Action<IPAddress,int> bind,
        Func<string,CancellationToken,Task<IPAddress[]>> resolve,Func<string,string>? publication=null){
        token.ThrowIfCancellationRequested();
        Validate();
        AddressCheck Result(string state,string message,NameCheck[]? names=null){
            // The display message includes local names and addresses. Log only
            // a bounded outcome, once per check, even for several failed aliases.
            string? issue=names==null?state switch {
                "busy"=>"The HTTPS port is unavailable. Check the port in Browser access.",
                "changed"=>"The adapter changed during the address check. Check Browser access again.",
                _=>"The selected adapter is unavailable. Check the private address in Browser access."
            }:names.Any(n=>n.state=="conflict")?"A browser name is already in use. Choose a different name in Browser access.":
              names.Any(n=>n.state is not ("ok" or "advertised" or "pending" or "inactive"))?
                "A browser name is unavailable or resolves incorrectly. Review name status in Browser access.":null;
            DesktopTrace.Log("CONTEXT","Browser access",names==null?"The address check stopped before name resolution.":
                names.Any(n=>n.state is "pending" or "inactive")?"Automatic name publication is pending or inactive.":
                issue==null?"Local address checks passed.":"The address check found a name problem.");
            if(issue!=null)DesktopTrace.Log("ERROR","Browser access",issue);
            return new(message,new(Ip,Port,DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),state,
                alreadyBound&&names!=null,names??[]));
        }
        var adapter=SelectedAdapter();
        if(adapter==null)return Result("unavailable","The selected private address is missing, ambiguous or on a different adapter. Restore it or choose another address.");
        var address=IPAddress.Parse(Ip);
        if(!alreadyBound){
            try{bind(address,Port);}
            catch(SocketException){return Result("busy","This HTTPS port is busy or unavailable on the selected address. Choose another port.");}
        }
        using var timeout=CancellationTokenSource.CreateLinkedTokenSource(token);
        timeout.CancelAfter(TimeSpan.FromSeconds(4));
        async Task<NameCheck> Lookup(string name){
            if(name.EndsWith(".local",StringComparison.Ordinal))
                return new(name,alreadyBound?publication?.Invoke(name)??"inactive":"inactive");
            try{
                var results=await resolve(name+".",timeout.Token).WaitAsync(timeout.Token).ConfigureAwait(false);
                if(results.Length==0)return new(name,"missing");
                // Duplicate records for one address are harmless. Additional
                // A or AAAA answers make the browser destination uncertain.
                if(!results.All(results[0].Equals))return new(name,"ambiguous");
                return new(name,address.Equals(results[0])?"ok":"wrong");
            }catch(SocketException error){
                return new(name,error.SocketErrorCode switch {
                    SocketError.HostNotFound or SocketError.NoData=>"missing",
                    SocketError.TimedOut=>"timeout",
                    _=>"failed"
                });
            }
            catch(OperationCanceledException) when(!token.IsCancellationRequested){return new(name,"timeout");}
            catch(TimeoutException){return new(name,"timeout");}
        }
        var checks=await Task.WhenAll(Aliases.Select(Lookup)).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        if(adapter!=SelectedAdapter())return Result("changed","The adapter changed during the check. Check again.");
        var problems=string.Join(" ",checks.Where(c=>c.state!="ok").Select(c=>c.name+(c.state switch {
            "inactive"=>" will be announced after saving and starting Browser access.",
            "advertised"=>" was announced. Test it on another device.",
            "pending"=>" is waiting for Windows to announce it.",
            "conflict"=>" is already in use. Choose another name.",
            "unavailable"=>" could not be announced. Use the numeric address.",
            "missing"=>" did not resolve. Check the local DNS entry.",
            "wrong"=>" points to a different address.",
            "ambiguous"=>" points to additional addresses.",
            "timeout"=>" lookup timed out. Check the DNS server and retry.",
            _=>" did not resolve because the DNS lookup failed. Check local DNS service and retry."
        })));
        if(problems!=""){
            var state=checks.All(c=>c.state==checks[0].state)?checks[0].state:"mixed";
            return Result(state,problems+(checks.Any(c=>c.state!="ok"&&c.name.EndsWith(".home.arpa",StringComparison.Ordinal))?" In local DNS, map each router name only to "+Ip+".":"")+
                (alreadyBound?" Use "+Urls[0]+" while checking the name.":""),checks);
        }
        return Result("ok",(alreadyBound?"ECC is using this port.":"The port was available.")+
            (Aliases.Length>0?" All names resolved locally.":"")+" Verify HTTPS and the certificate fingerprint from a second device.",checks);
    }
    // A stopped listener has no active name. Show the saved selection for the next start.
    internal static LanEndpoint ForDisplay(LanEndpoint saved,LanEndpoint? active)=>active??saved;
    private static string Local(string root,string name,bool writing=false){
        string dir=Path.Combine(root,"Config");
        if(writing||!Directory.Exists(dir))StorageInventory.CheckOwnership(root);
        for(var parent=new DirectoryInfo(dir);parent!=null;parent=parent.Parent){
            if(parent.LinkTarget!=null||parent.Exists&&(parent.Attributes&FileAttributes.ReparsePoint)!=0)
                throw new IOException("Linked LAN configuration storage is unavailable.");
        }
        Directory.CreateDirectory(dir);
        var path=Path.Combine(dir,name);
        if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0||
            File.Exists(path)&&(File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new IOException();
        return path;
    }
    internal static LanEndpoint Load(string root){
        var path=Local(root,"LanEndpoint.json");
        if(!File.Exists(path))return Default;
        if(new FileInfo(path).Length>4096)throw new InvalidDataException();
        return (JsonSerializer.Deserialize<LanEndpoint>(File.ReadAllBytes(path))??throw new InvalidDataException()).Validate();
    }
    private static void Write(string root,string name,byte[] bytes){
        var path=Local(root,name,true);
        var temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{
            using(var f=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                f.Write(bytes);
                f.Flush(true);
            }
            File.Move(temp,Local(root,name,true),true);
        }finally{if(File.Exists(temp))File.Delete(temp);}
    }
    internal void Save(string root)=>Write(root,"LanEndpoint.json",JsonSerializer.SerializeToUtf8Bytes(Validate()));
    internal X509Certificate2 Certificate(string root,IPAddress address,out Action commitCertificate){
        Validate();
        if(address.ToString()!=Ip)throw new InvalidDataException();
        commitCertificate=static ()=>{};
        var path=Local(root,"LanCertificate.bin");
        var entropy=JsonSerializer.SerializeToUtf8Bytes(new {Ip,Aliases});
        var now=DateTimeOffset.UtcNow;
        if(File.Exists(path)){
            if(new FileInfo(path).Length>65536)throw new InvalidDataException();
            try{
                var data=ProtectedData.Unprotect(File.ReadAllBytes(path),entropy,DataProtectionScope.CurrentUser);
                try{
                    var saved=X509CertificateLoader.LoadPkcs12(data,null,X509KeyStorageFlags.UserKeySet);
                    if(saved.HasPrivateKey&&saved.NotBefore.ToUniversalTime()<=now.UtcDateTime&&
                        saved.NotAfter.ToUniversalTime()>now.AddDays(7).UtcDateTime&&
                        saved.MatchesHostname(Ip,false,false)&&Aliases.All(a=>saved.MatchesHostname(a,false,false)))return saved;
                    saved.Dispose();
                    DesktopTrace.Log("WARN","Browser access","Renewing the local certificate. Verify the new fingerprint on each device.");
                }finally{CryptographicOperations.ZeroMemory(data);}
            }catch(CryptographicException){
                DesktopTrace.Log("WARN","Browser access","The previous local certificate cannot be used here. Verify the new fingerprint on each device.");
            }
        }
        using var key=ECDsa.Create(ECCurve.NamedCurves.nistP256);
        var csr=new CertificateRequest("CN=ECC LAN",key,HashAlgorithmName.SHA256);
        var san=new SubjectAlternativeNameBuilder();
        san.AddIpAddress(address);
        foreach(var alias in Aliases)san.AddDnsName(alias);
        csr.CertificateExtensions.Add(san.Build());
        csr.CertificateExtensions.Add(new X509BasicConstraintsExtension(false,false,0,true));
        csr.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature,true));
        csr.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(new OidCollection{new("1.3.6.1.5.5.7.3.1")},false));
        using var issued=csr.CreateSelfSigned(now.AddMinutes(-5),now.AddDays(365));
        var pfx=issued.Export(X509ContentType.Pfx);
        try{
            // Persist only after Kestrel has successfully bound the requested address.
            var encrypted=ProtectedData.Protect(pfx,entropy,DataProtectionScope.CurrentUser);
            // The configuration folder can change during the asynchronous bind.
            commitCertificate=()=>Write(root,"LanCertificate.bin",encrypted);
            return X509CertificateLoader.LoadPkcs12(pfx,null,X509KeyStorageFlags.UserKeySet);
        }finally{CryptographicOperations.ZeroMemory(pfx);}
    }
}
