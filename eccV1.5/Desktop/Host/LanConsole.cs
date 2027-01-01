using System.Diagnostics;
using System.Net;
using System.Net.NetworkInformation;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

using System.Text.Json;
using System.Threading.RateLimiting;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;

namespace Ecc.Desktop;

// Separate opt-in listener. No general filesystem, WebView messages or script execution.
internal sealed partial class LanConsole(string root, LanAccounts accounts, LanEndpoint endpoint, Func<string,string,string,LanGrant,Func<bool>,Task<string>> dispatch) : IAsyncDisposable
{
    private const string Area="LAN console";
    internal Func<object[]>? ProgramNotices {get;set;}
    internal Func<object?>? HostSettings {get;set;}
    internal Func<string,JsonElement?,Func<bool>,object?>? JournalView {get;set;}
    internal Func<string,int>? JournalUnread {get;set;}
    // Share one sequence across listener lifetimes and the desktop LAN bridge.
    // Keep IDs positive and above the updater's local range. A desktop with
    // retained notifications must also skip the IDs still linked after restart.
    private static int journalSequence=Random.Shared.Next(1<<26);
    static partial void CheckRetainedRequest(int id,ref bool used);
    internal static int NextBrowserRequest(){
        while(true){
            var id=0x7c00_0000|(Interlocked.Increment(ref journalSequence)&0x03ff_ffff);
            bool used=false;
            CheckRetainedRequest(id,ref used);
            if(!used)return id;
        }
    }
    internal Func<JsonElement,Func<bool>,CancellationToken,Task<object>>? AccessWorker,UpdateWorker;
    // Keep sessions alive throughout idle and REC checks. Account changes can
    // revoke approval until the last instant, so serialize admission with it.
    private readonly object handoffGate=new();
    private int hostChanging;
    private int inFlight;
    private bool sealedForUpdate;
    internal bool TrySealForUpdate(Func<bool> active,bool browserInstall=false){
        lock(handoffGate){
            // A deferred host change survives the end of its HTTP request.
            // Only the acknowledged browser installer owns that reservation.
            if(sealedForUpdate||inFlight!=0||(!browserInstall&&Volatile.Read(ref hostChanging)!=0)||
               disposed!=0||lifetime.IsCancellationRequested||!active())return false;
            sealedForUpdate=true;
            return true;
        }
    }
    internal Func<string,string,Func<bool>,CancellationToken,Task<string>>? ConfigWorker {get;set;}
    internal Action<string>? ConfigSaved {get;set;}
    internal Func<string,string,JsonElement,LanGrant,Func<bool>,CancellationToken,Task<object>>? PhoneWorker {get;set;}
    private readonly FixedWindowRateLimiter edits=Limit(30,60);
    private int Port=>endpoint.Port;
    private readonly string web=Path.Combine(root,"Desktop","Web");
    internal string Adapter=>adapterId;
    private WebApplication? host;
    private X509Certificate2? certificate;

    private string adapterId="";
    private System.Net.IPNetwork subnet;
    private CancellationToken lifetime;
    private readonly CancellationTokenSource stop=new();
    private readonly FixedWindowRateLimiter requests=Limit(80,10), actions=Limit(8,60);
    // Keep ten complete desktop loads independent of the signed-out page,
    // login, status polling and write budgets.
    private readonly FixedWindowRateLimiter assets=Limit(320,10);
    private readonly FixedWindowRateLimiter desktopAssets=Limit(640,10);
    // Keep the signed-out shell independent of the desktop-only allowlist.
    private static readonly HashSet<string> WebAssets=new(StringComparer.Ordinal){
        "remote.css","remote.js","desktop.css","header.css","header.js","diagnostics.js",
        "dashboard.css","dashboard.js","tools.css","editors.css","settings.css",
        "operations.css","discord.css","agents.css","performance.js","performance.css",
        "personalize.css","icons.js","embed-editor.js","embed-editor.css",
        "reply-library.js","reply-library.css","landscape.svg","art.js","images.js"
    };
    private static readonly HashSet<string> DesktopAssets=new(StringComparer.Ordinal){
        "overview-side.css","overview-side.js","mod-view.css","mod-plan.js",
        "mod-view.js","tools.js","editors.js","wizard.css","planning.css","planning.js",
        "history.js","maintenance.js","operations.js","discord.js","agent-tools.css",
        "agent-tools.js","agents.js","layout.js","window-layout.js","customize.js",
        "customize.css","windows.js","desktop.js","detect.js","wizard.js","settings.js",
        "settings-runtime.js","patch-dialogs.js","patch-dialogs.css","context-menus.js",
        "context-menus.css","lifetime.js","lifetime.css"
    };
    private string desktopDocument="";
    private const string Policy="default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'";
    // Only the fixed tile-picker stylesheet built by windows.js may run inline.
    private const string WindowStyle=" 'sha256-DyOrYpl9s54iohi0umiQ+sPcMUBzzGljItQr/QFB1Fg='";
    private string BuildDesktopDocument()
    {
        var html=File.ReadAllText(Path.Combine(web,"index.html"));
        var login=File.ReadAllText(Path.Combine(web,"remote.html"));
        const string diagnostics="<script defer src=\"diagnostics.js\"></script>";
        var start=login.IndexOf("<body>",StringComparison.Ordinal);
        var end=login.LastIndexOf("</body>",StringComparison.Ordinal);
        if(start<0||end<start+6||!html.Contains(diagnostics)||!html.Contains("</body>"))
            throw new InvalidDataException("Unexpected desktop or login document.");
        var controls=login[(start+6)..end];
        if(controls.Contains("<script",StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Unexpected script in login controls.");
        html=html.Replace("<script defer src=\"browser-preview.js\"></script>","")
                 .Replace("<script defer src=\"settings-preview.js\"></script>","");
        if(html.Contains("-preview.js"))throw new InvalidDataException("Unexpected desktop preview script.");
        return html.Replace(diagnostics,"<script defer src=\"lan-session.js\"></script>"+diagnostics)
                   .Replace("</body>","<template id=\"lanControls\">"+controls+"</template></body>");
    }
    // Ten foreground host boards at two polls per second plus refreshes.
    // Keep read traffic from consuming the budget for controls and sign-out.
    private readonly FixedWindowRateLimiter statusReads=Limit(240,10);
    // Bound even deliberately noisy authenticated clients independently of
    // the command budget. Only indexes into these fixed tables reach the log.
    private readonly FixedWindowRateLimiter interfaceReports=Limit(12,60);
    // A lost 204 can return the same report in a later timing envelope.
    // Remember only the last 128 accepted identities per listener. A repeated
    // report consumes no rate permit, even on concurrent requests.
    private readonly record struct ReportKey(Guid Login,long Page,int Request,int Code,int Operation,int Reason);
    private readonly Queue<ReportKey> reportOrder=new();
    private readonly HashSet<ReportKey> recentReports=new();
    private bool ReserveReport(ReportKey key){
        lock(reportOrder){
            if(recentReports.Contains(key))return false;
            using var permit=interfaceReports.AttemptAcquire();
            if(!permit.IsAcquired)return false;
            if(reportOrder.Count>=128)recentReports.Remove(reportOrder.Dequeue());
            recentReports.Add(key);
            reportOrder.Enqueue(key);
            return true;
        }
    }
    // Keep the browser transport and desktop message decoder on the same vocabulary.
    private static readonly string[] FailureAssets=DesktopTrace.FailureAssets;
    private static readonly string[] FailureStages=DesktopTrace.FailureStages;
    private static readonly string[] ReportActions="unknown startup click change submit start stop restart startAll stopAll addProfile serverAuth openJournal copy clear collapse send updateBadge confirm connect openEcc save cancel apply refresh".Split(' ');
    private static readonly string[] ReportReasons="unknown resource load initialize execute reject TypeError ReferenceError SyntaxError RangeError Error deliveryUnknown refreshFailed".Split(' ');
    // The device is a fresh GUID per login. This numeric tag detects an old tab
    // after a cookie change. Only the authenticated grant confers access.
    private static long? TimingSession(LanGrant grant)=>grant.Ecc&&Guid.TryParseExact(grant.Device,"N",out _)?
        Convert.ToInt64(grant.Device[..12],16):null;
    private readonly FixedWindowRateLimiter logins=Limit(12,60);
    private readonly System.Collections.Concurrent.ConcurrentDictionary<Guid,long> usedTasks=new();
    private readonly SemaphoreSlim taskSlots=new(6);
    private const string Cookie="__Host-ECC";
    private int disposed;
    partial void PublishNames(IPAddress address,string id);
    partial void WithdrawNames();
    public string Url {get;private set;}="";

    public string Fingerprint {get;private set;}="";
    private static FixedWindowRateLimiter Limit(int count,int seconds)=>new(new(){
        PermitLimit=count,Window=TimeSpan.FromSeconds(seconds),QueueLimit=0
    });
    private static bool IsPrivate(IPAddress? ip)=>ip?.GetAddressBytes() is
        [10,_,_,_] or [192,168,_,_] or [172,>=16 and <=31,_,_];
    private static IEnumerable<(string Id,UnicastIPAddressInformation Nic)> Interfaces()=>
        NetworkInterface.GetAllNetworkInterfaces()
            .Where(n=>n.OperationalStatus==OperationalStatus.Up&&
                n.NetworkInterfaceType is NetworkInterfaceType.Ethernet or NetworkInterfaceType.Wireless80211 or NetworkInterfaceType.GigabitEthernet)
            .SelectMany(n=>n.GetIPProperties().UnicastAddresses
                .Where(x=>IsPrivate(x.Address)&&x.PrefixLength is >0 and <32)
                .Select(x=>(n.Id,x)));
    public static string[] Addresses()=>Interfaces().Select(x=>x.Nic.Address.ToString()).Distinct().ToArray();
    internal static string[] AdapterIds(string ip)=>Interfaces().Where(x=>x.Nic.Address.ToString()==ip).Select(x=>x.Id).Distinct().ToArray();
    internal bool Available()=>StillLocal(IPAddress.Parse(endpoint.Ip));
    private bool StillLocal(IPAddress? address)
    {
        try{
            if(address==null||address.ToString()!=endpoint.Ip)return false;
            var found=Interfaces().Where(x=>x.Nic.Address.Equals(address)).ToArray();
            return found.Length==1&&found[0].Id==adapterId&&found[0].Nic.PrefixLength==subnet.PrefixLength;
        }catch(NetworkInformationException){return false;}
    }

    public async Task StartAsync(CancellationToken token)
    {
        ObjectDisposedException.ThrowIf(disposed!=0,this);
        if(host!=null)throw new InvalidOperationException("The console is already running.");
        token.ThrowIfCancellationRequested();
        var start=Stopwatch.GetTimestamp();
        DesktopTrace.Log("DEBUG",Area,"Checking the selected private interface and console assets.");
        try{
            var ip=endpoint.Validate().Ip;
            if(!accounts.HasOwner)throw new InvalidOperationException();
            var selected=Interfaces().SingleOrDefault(x=>x.Nic.Address.ToString()==ip);
            var nic=selected.Nic
                ??throw new InvalidOperationException("Choose an active private Ethernet or Wi-Fi address.");
            adapterId=selected.Id;
            if(endpoint.Adapter!=""&&adapterId!=endpoint.Adapter)throw new InvalidOperationException();
            subnet=new System.Net.IPNetwork(nic.Address,nic.PrefixLength);
            foreach(var file in WebAssets.Concat(DesktopAssets).Append("remote.html").Append("index.html"))
                if(!File.Exists(Path.Combine(web,file)))throw new FileNotFoundException("Remote console assets missing.");
            desktopDocument=BuildDesktopDocument();
            Url=endpoint.Urls[0];
            lifetime=token;
            certificate=endpoint.Certificate(root,nic.Address,out var commitCertificate);
            Fingerprint=certificate.GetCertHashString(HashAlgorithmName.SHA256);
            var builder=WebApplication.CreateEmptyBuilder(new WebApplicationOptions{ContentRootPath=web});
            builder.WebHost.UseKestrel(o=>{
                o.AddServerHeader=false;
                o.Limits.MaxConcurrentConnections=32;
                o.Limits.MaxRequestBodySize=4096;
                o.Limits.RequestHeadersTimeout=TimeSpan.FromSeconds(8);
                o.Listen(nic.Address,Port,listen=>listen.UseHttps(certificate));
            });
            host=builder.Build();
            host.Run(Handle);
            await host.StartAsync(token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            commitCertificate();
            PublishNames(nic.Address,adapterId);
            DesktopTrace.Log("CONTEXT",Area,"Browser control started on the selected private subnet with individual sign-in.");
        }catch(Exception e){
            DesktopTrace.Log("ERROR",Area,"Could not start browser control ("+e.GetType().Name+"). Check the network adapter, HTTPS and port.");
            await DisposeAsync().ConfigureAwait(false);
            throw;
        }finally{DesktopTrace.Log("PERF",Area,"Preparing the HTTPS listener",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
    }

    internal static async Task<bool> PanelAsset(HttpContext c){
        var path=c.Request.Path.Value;
        if(path is not ("/lan-users.css" or "/lan-users.js"))return false;
        await using var stream=typeof(LanConsole).Assembly.GetManifestResourceStream(path[1..]);
        if(stream==null)return false;
        c.Response.ContentType=path.EndsWith(".js",StringComparison.Ordinal)?"text/javascript; charset=utf-8":"text/css; charset=utf-8";
        c.Response.ContentLength=stream.Length;
        if(c.Request.Method!="HEAD")await stream.CopyToAsync(c.Response.Body,c.RequestAborted);
        return true;
    }
    // Only top-level page routes get human-readable errors. Never echo request data
    // or turn a denied API or script request into a document.
    private static Task PageRefusal(HttpContext c,int status,string message){
        c.Response.StatusCode=status;
        if(c.Request.Method!="GET"||c.Request.Path.Value is not ("/" or "/ecc" or "/desktop"))return Task.CompletedTask;
        c.Response.ContentType="text/plain; charset=utf-8";
        return c.Response.WriteAsync(message,c.RequestAborted);
    }
    private async Task Handle(HttpContext c)
    {
        var q=c.Request;
        var r=c.Response;
        var peer=c.Connection.RemoteIpAddress;
        r.Headers.CacheControl="no-store";
        r.Headers.ContentSecurityPolicy=Policy;
        r.Headers.XContentTypeOptions="nosniff";
        r.Headers["Referrer-Policy"]="no-referrer";
        if(disposed!=0||lifetime.IsCancellationRequested||!q.IsHttps||!IsPrivate(peer)||!subnet.Contains(peer!)||
           !endpoint.Urls.Contains("https://"+q.Host.Value,StringComparer.OrdinalIgnoreCase)||q.QueryString.HasValue){
            await PageRefusal(c,403,"Address rejected. Copy the full active HTTPS link from ECC Browser access, including the port and no query string. Connect on the selected private network.");
            return;
        }
        var path=q.Path.Value;
        var access=q.Method=="GET"&&q.Cookies[Cookie] is {Length:64} session?accounts.Resolve(session):null;
        using var lease=(q.Method=="GET"?(access?.Ecc==true?desktopAssets:assets):q.Method=="POST"&&path=="/api/status"?statusReads:requests).AttemptAcquire();
        if(!lease.IsAcquired){await PageRefusal(c,429,"Too many requests. Wait 10 seconds and reload the page.");return;}
        if(!StillLocal(c.Connection.LocalIpAddress)){
            await PageRefusal(c,403,"Network address changed. Check the selected adapter and restart Browser access in ECC.");
            return;
        }
        if(q.Method=="GET"){
            if(await PanelAsset(c))return;
            if(path is "/patch.png" or "/branding/patch.png" or "/branding/logo.png"){
                var image=Path.Combine(root,"Config","Branding",path=="/branding/logo.png"?"official-ecc-logo.png":"patchy.png");
                if(!File.Exists(image)){r.StatusCode=404;return;}
                r.ContentType="image/png";
                await r.SendFileAsync(image,c.RequestAborted);
                return;
            }
            string file;
            if(path is "/" or "/ecc")file="remote.html";
            else if(path is {Length:>1} && path[0]=='/' && WebAssets.Contains(path[1..]))file=path[1..];
            else if(path is "/desktop" or "/lan-session.js" || path is {Length:>1} && path[0]=='/' && DesktopAssets.Contains(path[1..])){
                if(access==null){
                    if(path=="/desktop")r.Redirect("/ecc");
                    else r.StatusCode=401;
                    return;
                }
                if(!access.Ecc){await PageRefusal(c,403,"This account cannot open ECC. Return to /ecc or ask the Owner to review browser permissions.");return;}
                if(path=="/desktop"){
                    r.Headers.ContentSecurityPolicy=Policy.Replace("style-src 'self'","style-src 'self'"+WindowStyle);
                    r.ContentType="text/html; charset=utf-8";
                    await r.WriteAsync(desktopDocument,c.RequestAborted);
                    return;
                }
                file=path=="/lan-session.js"?"remote.js":path[1..];
            }
            else {r.StatusCode=404;return;}
            r.ContentType=Path.GetExtension(file) switch{
                ".html"=>"text/html; charset=utf-8",".js"=>"text/javascript; charset=utf-8",
                ".svg"=>"image/svg+xml",_=>"text/css; charset=utf-8"};
            await r.SendFileAsync(Path.Combine(web,file),c.RequestAborted);
            return;
        }
        if(q.Method!="POST"||path is not ("/api/login" or "/api/logout" or "/api/status" or "/api/journal" or "/api/host" or "/api/action" or "/api/account" or "/api/config" or "/api/timing" or "/api/exit-review" or "/api/workspace")){r.StatusCode=404;return;}
        if(!string.Equals(q.Headers.Origin.ToString(),"https://"+q.Host.Value,StringComparison.OrdinalIgnoreCase)||!q.HasJsonContentType()){r.StatusCode=403;return;}
        if((path is "/api/account" or "/api/workspace" or "/api/config")&&c.Features.Get<Microsoft.AspNetCore.Http.Features.IHttpMaxRequestBodySizeFeature>() is {IsReadOnly:false} size){
            size.MaxRequestBodySize=65536;
            // Only an authenticated owner may request the larger Discord body budget.
            if(path=="/api/workspace"&&q.ContentLength is >65536 and <=8388608&&
               q.Cookies[Cookie] is {Length:>0} key&&accounts.Resolve(key)?.Role=="Owner")
                size.MaxRequestBodySize=8388608;
        }
        await ProcessApi(c);
    }
    private static CookieOptions Options(bool remember=false)=>new(){
        Secure=true,HttpOnly=true,SameSite=SameSiteMode.Strict,Path="/",
        MaxAge=remember?TimeSpan.FromDays(30):null
    };
    internal async Task ProcessApi(HttpContext c){
        var q=c.Request;
        var r=c.Response;
        var path=q.Path.Value;
        var start=Stopwatch.GetTimestamp();
        var action=path=="/api/status"?"status":"access";
        var requestArea=Area;
        var token=q.Cookies[Cookie]??"";
        using var cancel=CancellationTokenSource.CreateLinkedTokenSource(c.RequestAborted,lifetime,stop.Token);
        cancel.CancelAfter(TimeSpan.FromSeconds(10));
        lock(handoffGate){
            if(sealedForUpdate){
                // Allow only a generic restart notice to existing sessions.
                // No status data, command or account write can cross the seal.
                r.StatusCode=503;
                if(path=="/api/status"&&token.Length==64&&accounts.ResolveCurrent(token) is {Ecc:true})
                    r.Headers["X-ECC-Restart"]="update";
                return;
            }
            inFlight++;
        }
        try{
            using var doc=await JsonDocument.ParseAsync(q.Body,new(){MaxDepth=path=="/api/workspace"?8:path is "/api/account" or "/api/config"?5:2},cancel.Token);
            var body=doc.RootElement;
            if(body.ValueKind!=JsonValueKind.Object)throw new JsonException();
            var count=body.EnumerateObject().Count();
            string Read(string name)=>body.TryGetProperty(name,out var p)&&p.ValueKind==JsonValueKind.String?p.GetString()!:throw new JsonException();
            if(path=="/api/login"){
                using var permit=logins.AttemptAcquire();
                if(!permit.IsAcquired){r.StatusCode=429;return;}
                if(count!=4||!body.TryGetProperty("remember",out var flag)||flag.ValueKind is not (JsonValueKind.True or JsonValueKind.False))throw new JsonException();
                var remember=flag.GetBoolean();
                var session=accounts.Login(Read("username"),Read("password"),remember,Read("device"));
                if(session==null){r.StatusCode=401;return;}
                if(disposed!=0||cancel.IsCancellationRequested){accounts.Logout(session);r.StatusCode=401;return;}
                if(token.Length!=0)accounts.Logout(token);
                r.Cookies.Append(Cookie,session,Options(remember));
                await r.WriteAsJsonAsync(new{ok=true},cancel.Token);
                return;
            }
            if(path=="/api/logout"){
                if(count!=0)throw new JsonException();
                if(token.Length!=0)accounts.Logout(token);
                r.Cookies.Delete(Cookie,Options());
                r.StatusCode=204;return;
            }
            var grant=token.Length==0?null:accounts.Resolve(token);
            if(grant==null){r.StatusCode=401;return;}
            // Return only the numeric correlation for a refused operation.
            // Keep account names, cookies and untrusted payloads out of links.
            int feedbackId=0;
            void Track(string family,string op,string target){
                feedbackId=NextBrowserRequest();
                var profile=target.Length==0?"":$" for [{target}]";
                requestArea=$"Browser tools · {family} {op}{profile} · request {feedbackId}";
            }
            void LinkFailure(bool desktopSave=false){
                if(feedbackId>0&&!r.HasStarted&&accounts.JournalReader(token,grant)!=null){
                    r.Headers["X-ECC-Journal-Request"]=feedbackId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    if(desktopSave)r.Headers["X-ECC-Journal-Source"]="desktop";
                }
            }
            if(path=="/api/account"){
                var op=Read("op");
                if(op is not ("Me" or "Preferences" or "Forget")&&!grant.CanManage){r.StatusCode=403;return;}
                try{
                    var view=accounts.ManageRemote(token,body);
                    if(accounts.Resolve(token)==null){r.StatusCode=401;return;}
                    await r.WriteAsJsonAsync(new{ok=true,view},cancel.Token);
                }catch(LanAccountException ex){
                    DesktopTrace.Log("WARN",Area,$"User management denied for {grant.Username} device {grant.Device}.");
                    r.StatusCode=403;
                    await r.WriteAsJsonAsync(new{ok=false,error=ex.Message},cancel.Token);
                }
                return;
            }
            if(!grant.Ecc){
                if(path!="/api/status"||count!=0){r.StatusCode=403;return;}
                await r.WriteAsJsonAsync(Filter(default,grant),cancel.Token);
                return;
            }
            if(path=="/api/host"){
                bool OwnerActive()=>disposed==0&&!lifetime.IsCancellationRequested&&accounts.IsOwnerSession(token,grant);
                if(grant.Role!="Owner"||!OwnerActive()){r.StatusCode=403;return;}
                var op=Read("op");
                var worker=op switch{
                    "AccessStatus" or "SaveAccess" or "StopAccess"=>AccessWorker,
                    "StorageReview" or "UpdateStatus" or "CheckRelease" or "DownloadRelease" or "CancelUpdate" or "InstallUpdate" or "SaveUpdatePreferences" or "LaterRelease"=>UpdateWorker,
                    _=>null
                };
                if(worker==null||body.EnumerateObject().Select(x=>x.Name).Distinct().Count()!=count){r.StatusCode=400;return;}
                action=op;
                bool confirm=op is "InstallUpdate" or "SaveAccess" or "StopAccess" or "SaveUpdatePreferences";
                if(count!=(op switch{"SaveAccess"=>6,"SaveUpdatePreferences"=>5,"InstallUpdate"=>3,_=>confirm?2:1}))throw new JsonException();
                // Only the authenticated host can issue this number. Never accept an
                // ID from request JSON or send a password to the deferred worker.
                if(op=="InstallUpdate"){
                    feedbackId=NextBrowserRequest();
                    requestArea=$"Browser update admission · request {feedbackId}";
                    LinkFailure();
                    DesktopTrace.Log("DEBUG",requestArea,"Checking the Owner confirmation before reviewing the staged version.");
                }
                if(confirm){
                    using var permit=logins.AttemptAcquire();
                    if(!permit.IsAcquired){r.StatusCode=429;return;}
                    if(!accounts.ConfirmOwner(token,grant,Read("password"))){
                        DesktopTrace.Log("CONTEXT",op=="InstallUpdate"?requestArea:Area,"Owner confirmation declined for "+op+". No change was submitted.");
                        await r.WriteAsJsonAsync(new{ok=false,error="Owner password was not confirmed."},cancel.Token);
                        return;
                    }
                }
                var change=op is not ("AccessStatus" or "UpdateStatus" or "StorageReview");
                if(op=="StorageReview")cancel.CancelAfter(TimeSpan.FromSeconds(25));
                if(change&&Interlocked.CompareExchange(ref hostChanging,1,0)!=0){r.StatusCode=409;return;}
                var deferred=false;
                try{
                    cancel.Token.ThrowIfCancellationRequested();
                    if(!OwnerActive()){r.StatusCode=403;return;}
                    var input=op switch{
                        "SaveAccess"=>JsonSerializer.SerializeToElement(new{op,ip=Read("ip"),port=body.GetProperty("port").GetInt32(),aliases=body.GetProperty("aliases"),autoStart=body.GetProperty("autoStart").GetBoolean()}),
                        "InstallUpdate"=>JsonSerializer.SerializeToElement(new{op,version=Read("version"),admissionId=feedbackId}),
                        "SaveUpdatePreferences"=>JsonSerializer.SerializeToElement(new{op,channel=Read("channel"),automatic=body.GetProperty("automatic").GetBoolean(),download=body.GetProperty("download").GetBoolean()}),
                        _=>JsonSerializer.SerializeToElement(new{op})
                    };
                    if(change)DesktopTrace.Log("DEBUG",requestArea,"Owner requested "+op+".");
                    var view=await worker(input,OwnerActive,cancel.Token);
                    // A read or change can finish after the requesting device
                    // was revoked. Withhold both the view and deferred work.
                    if(!OwnerActive()){r.StatusCode=403;return;}
                    if(change)DesktopTrace.Log("CONTEXT",requestArea,"Accepted owner request for "+op+".");
                    await r.WriteAsJsonAsync(new{ok=true,view},cancel.Token);
                    if(op is "StopAccess" or "InstallUpdate"){
                        var disconnected=c.RequestAborted;
                        var finish=op=="InstallUpdate"
                            ?JsonSerializer.SerializeToElement(new{op="FinishInstallUpdate",version=Read("version"),admissionId=feedbackId})
                            :JsonSerializer.SerializeToElement(new{op="Finish"+op,version=""});
                        r.OnCompleted(()=>{
                            // Listener shutdown waits for outstanding requests, including this one.
                            _=Task.Run(async ()=>{
                                try{
                                    // Acknowledgement is not execution. The Owner may sign out
                                    // while this response is still crossing the network.
                                    if(!disconnected.IsCancellationRequested&&OwnerActive())await worker(finish,OwnerActive,CancellationToken.None);
                                    else{
                                        DesktopTrace.Log("CONTEXT",requestArea,op+" cancelled before dispatch. Host settings were left unchanged.");
                                        DesktopTrace.Log("ERROR",requestArea,disconnected.IsCancellationRequested?"The browser disconnected before acknowledgement.":"Owner access expired or was revoked before dispatch.");
                                    }
                                }
                                catch(Exception ex){DesktopTrace.Log("ERROR",requestArea,op+" interrupted ("+ex.GetType().Name+"). Review host status.");}
                                finally{Interlocked.Exchange(ref hostChanging,0);}
                            });
                            return Task.CompletedTask;
                        });
                        deferred=true;
                    }
                }catch(LanAccountException ex){
                    if(!OwnerActive()){r.StatusCode=403;return;}
                    await r.WriteAsJsonAsync(new{ok=false,error=ex.Message},cancel.Token);
                }finally{if(change&&!deferred)Interlocked.Exchange(ref hostChanging,0);}
                return;
            }
            if(path=="/api/journal"){
                action="journal";
                requestArea="Browser Journal · request "+NextBrowserRequest();
                DesktopTrace.Log("DEBUG",requestArea,"Checking current Owner access and Journal request fields.");
                if(accounts.JournalReader(token,grant) is not {} reader){
                    DesktopTrace.Log("CONTEXT",requestArea,"Journal access requires an active Owner with logs permission.");
                    r.StatusCode=403;return;
                }
                bool Authorized()=>disposed==0&&!cancel.IsCancellationRequested&&accounts.JournalReader(token,grant)==reader;
                if(count!=0){
                    bool Positive(string key)=>body.TryGetProperty(key,out var value)&&value.ValueKind==JsonValueKind.Number&&
                        value.TryGetInt64(out var n)&&n>0;
                    if(count!=3||!Positive("id")||!Positive("revision")||
                       !body.TryGetProperty("action",out var change)||change.ValueKind!=JsonValueKind.String||
                       change.GetString() is not ("read" or "acknowledge" or "resolve" or "reopen"))throw new JsonException();
                }
                if(!Authorized()){r.StatusCode=403;return;}
                object? view;
                if(JournalView is {} journal)view=journal(reader,count==0?null:body,Authorized);
                else if(count==0&&ProgramNotices!=null)view=new{ok=true,events=ProgramNotices()};
                else{r.StatusCode=503;return;}
                if(!Authorized()){r.StatusCode=403;return;}
                if(view==null){
                    r.StatusCode=409;
                    DesktopTrace.Log("CONTEXT",requestArea,"Journal change refused. Refresh the current entry before retrying.");
                    await r.WriteAsJsonAsync(new{ok=false,error="Journal entry changed. Refresh the Journal before retrying."},cancel.Token);
                    return;
                }
                await r.WriteAsJsonAsync(view,cancel.Token);
                DesktopTrace.Log("CONTEXT",requestArea,count==0?"Owner viewed redacted Journal activity.":"Owner updated a current Journal entry.");
                return;
            }
            var prefix="";
            var revision="";
            if(path=="/api/workspace"){
                action="workspace";
                if(Read("device")!=grant.Device){
                    DesktopTrace.Log("WARN",Area,$"{grant.Username} device {grant.Device} denied browser tool access.");
                    r.StatusCode=403;return;
                }
                var family=Read("family");var op=Read("op");prefix=Read("prefix");
                if(q.ContentLength>65536&&(family!="integration"||op is not ("embed-send" or "reply-batch" or "reply-save"))){
                    r.StatusCode=413;return;
                }
                var scoped=(family,op) switch{
                    ("phone","review" or "approve" or "cancel" or "result")=>true,
                    ("game","overview" or "players" or "check" or "catalog" or "command" or "chat" or "inspect" or "verify" or "fika" or "hytale")=>true,
                    ("manage","profile" or "update")=>true,
                    ("launcher","inspect" or "update" or "apply" or "restore")=>true,
                    ("mods","list" or "identify" or "search" or "details" or "download" or "install" or "enable" or "disable" or "check" or "link" or "update")=>true,
                    ("integration","embeds" or "embed-send" or "replies" or "reply-save" or "reply-delete" or "reply-batch" or "providers" or "provider-save")=>false,
                    ("performance","History" or "Capacity")=>false,
                    ("manage","schedules" or "save" or "pause" or "resume" or "delete")=>false,
                    ("social","discord-list" or "discord-send" or "discord-connect" or "discord-disconnect" or "agents-list" or "agents-chat")=>false,
                    _=>throw new JsonException()
                };
                if(count!=6||!Guid.TryParseExact(Read("id"),"D",out var taskId)||
                    scoped!=(prefix.Length>0)||prefix.Length>32||!prefix.All(ch=>char.IsAsciiLetterOrDigit(ch)||ch is '_' or '-')||
                    !body.TryGetProperty("args",out var args)||args.ValueKind!=JsonValueKind.Object)throw new JsonException();
                bool Authorized(LanGrant? g)=>g!=null&&g.Device==grant.Device&&(g.Role=="Owner"||
                    family=="game"&&(op switch{
                        "overview"=>new[]{"players","chat","commands","verify"}.Any(k=>g.CanUse(k,prefix)),
                        "chat" or "players" or "verify"=>g.CanUse(op,prefix),
                        "catalog" or "command"=>g.CanUse("commands",prefix),
                        _=>false
                    }));
                if(!Authorized(grant)){
                    DesktopTrace.Log("WARN",Area,$"{grant.Username} device {grant.Device} denied {family}/{op} on {prefix}.");
                    r.StatusCode=403;return;
                }
                var now=Environment.TickCount64;
                foreach(var pair in usedTasks)if(pair.Value<now)usedTasks.TryRemove(pair.Key,out _);
                if(!usedTasks.TryAdd(taskId,now+180000)){r.StatusCode=409;return;}
                if(!taskSlots.Wait(0)){r.StatusCode=429;return;}
                try{
                    // Allow the 90 s provider deadline and 105 s desktop relay to report before the browser gives up.
                    cancel.CancelAfter(TimeSpan.FromSeconds(110));
                    bool Current()=>disposed==0&&!cancel.IsCancellationRequested&&Authorized(accounts.ResolveCurrent(token));
                    var audit=$"{grant.Username} device {grant.Device} · {family}/{op} {prefix} · {taskId}";
                    var integrationSave=family=="integration"&&op is "reply-save" or "reply-delete" or "reply-batch" or "provider-save";
                    if(integrationSave||scoped&&(family is "mods" or "manage" or "launcher"||family=="game"&&op is "verify" or "hytale"))
                        Track(family,op,prefix);
                    DesktopTrace.Log("DEBUG",requestArea,audit+" sent for desktop validation.");
                    if(integrationSave)
                        DesktopTrace.Log("CONTEXT",requestArea,"Checking the saved connection or reply settings on the desktop before applying this browser change.");
                    if(family=="phone"){
                        if(PhoneWorker==null||grant.Role!="Owner"){r.StatusCode=403;return;}
                        try{
                            var view=await PhoneWorker(prefix,op,args,grant,
                                ()=>disposed==0&&accounts.IsOwnerSession(token,grant),cancel.Token).WaitAsync(cancel.Token);
                            if(!Current()){r.StatusCode=401;return;}
                            await r.WriteAsJsonAsync(new{ok=true,view},cancel.Token);
                        }catch(Exception ex) when(ex is not OperationCanceledException){
                            DesktopTrace.Log("WARN",Area,audit+" refused or unavailable ("+ex.GetType().Name+").");
                            r.StatusCode=409;
                        }
                        return;
                    }
                    var payload=JsonSerializer.Serialize(new{family,op,args,device=grant.Device});
                    using var answer=JsonDocument.Parse(await dispatch(action,prefix,payload,grant,Current).WaitAsync(cancel.Token));
                    if(!Current()){r.StatusCode=401;return;}
                    if(!answer.RootElement.GetProperty("ok").GetBoolean()){
                        var reported=answer.RootElement.TryGetProperty("reported",out var flagReported)&&flagReported.ValueKind==JsonValueKind.True;
                        DesktopTrace.Log(reported?"DEBUG":"ERROR",requestArea,integrationSave
                            ?"The desktop did not confirm the settings change. Reopen the saved connection or reply and check its values before retrying."
                            :audit+" unconfirmed. Review current state before retrying.");
                        if(!reported)LinkFailure();
                        else if(integrationSave&&answer.RootElement.TryGetProperty("saveRequest",out var nativeId)&&
                            nativeId.ValueKind==JsonValueKind.Number&&nativeId.TryGetInt32(out var saveId)&&saveId>0){
                            feedbackId=saveId;
                            LinkFailure(desktopSave:true);
                        }
                        r.StatusCode=409;return;
                    }
                    DesktopTrace.Log("CONTEXT",requestArea,audit+" completed.");
                    await r.WriteAsJsonAsync(new{ok=true,view=answer.RootElement.GetProperty("view")},cancel.Token);
                }finally{taskSlots.Release();}
                return;
            }
            if(path=="/api/exit-review"){
                action="exit-review";
                if(grant.Role!="Owner"||count!=1||Read("confirm")!="review"){
                    DesktopTrace.Log("WARN",Area,$"{grant.Username} device {grant.Device} denied desktop exit review.");
                    r.StatusCode=403;return;
                }
                using var permit=actions.AttemptAcquire();
                if(!permit.IsAcquired){r.StatusCode=429;return;}
                bool Current()=>disposed==0&&!cancel.IsCancellationRequested&&accounts.IsOwnerSession(token,grant);
                DesktopTrace.Log("DEBUG",Area,$"{grant.Username} device {grant.Device} requested local exit review.");
                using var decision=JsonDocument.Parse(await dispatch(action,"","",grant,Current).WaitAsync(cancel.Token));
                if(!Current()){r.StatusCode=401;return;}
                var accepted=decision.RootElement.GetProperty("ok").GetBoolean();
                DesktopTrace.Log(accepted?"CONTEXT":"ERROR",Area,accepted?"Exit review sent to the desktop operator.":"Exit review unavailable. Check the desktop.");
                await r.WriteAsJsonAsync(new{ok=accepted,message="Confirm exit on the host desktop.",error=accepted?null:"Desktop busy. Review exit locally."},cancel.Token);
                return;
            }
            if(path=="/api/timing"){
                var inputCount=0;
                var inputP95=0;
                int Number(string name,int min,int max){
                    if(!body.TryGetProperty(name,out var value)||value.ValueKind!=JsonValueKind.Number||
                        !value.TryGetInt32(out int n)||n<min||n>max)throw new JsonException();
                    return n;
                }
                bool detailed=body.TryGetProperty("timingSession",out var sessionTag);
                long page=0;
                if(detailed){
                    if(count is not (14 or 18 or 22 or 26)||sessionTag.ValueKind!=JsonValueKind.Number||
                       !sessionTag.TryGetInt64(out long tag)||tag!=TimingSession(grant)||
                       !body.TryGetProperty("page",out var tab)||tab.ValueKind!=JsonValueKind.Number||
                       !tab.TryGetInt64(out page)||page is <1 or >9007199254740991)throw new JsonException();
                }else if(count is not (3 or 5 or >=8 and <=12))throw new JsonException();
                int frames=Number("frames",1,60000),slow=Number("slow",0,frames),elapsed=Number("elapsed",5000,120000);
                if(count>=5){
                    inputCount=Number("inputCount",0,128);
                    inputP95=Number("inputP95",0,120000);
                }
                if(count>=8){
                    int missed=Number("missed",slow,frames);
                    if(!body.TryGetProperty("peak",out var p)||p.ValueKind!=JsonValueKind.Number||
                        !p.TryGetDouble(out var peak)||!double.IsFinite(peak)||peak<0||peak>elapsed+1||
                        !body.TryGetProperty("counts",out var counts)||counts.ValueKind!=JsonValueKind.Array||
                        counts.GetArrayLength()!=12)throw new JsonException();
                    var totals=new int[12];
                    for(int i=0;i<totals.Length;i++)
                        if(counts[i].ValueKind!=JsonValueKind.Number||!counts[i].TryGetInt32(out totals[i])||
                            totals[i] is <0 or >65535)throw new JsonException();
                    // Only fixed labels and numbers enter the journal. Browser events
                    // describe the client and cannot establish a host command outcome.
                    string device=$"Browser device {grant.Device}";
                    if(count>8){
                        var failures=new HashSet<(int Code,int Op,int Reason,int Request)>();
                        int reports=detailed?(count-10)/4:count-8;
                        for(int i=0;i<reports;i++){
                            int code=Number("failure"+i,0,FailureStages.Length*100-1);
                            int op=detailed?Number("operation"+i,0,ReportActions.Length-1):0;
                            int reason=detailed?Number("reason"+i,0,ReportReasons.Length-1):0;
                            int request=detailed?Number("request"+i,1,int.MaxValue):0;
                            if(code%100>=FailureAssets.Length||!failures.Add((code,op,reason,request)))throw new JsonException();
                            if(ReportReasons[reason] is "deliveryUnknown" or "refreshFailed" &&
                               (FailureAssets[code%100]!="remote.js"||FailureStages[code/100]!="execute"||
                                ReportActions[op] is not ("start" or "stop" or "restart")))throw new JsonException();
                        }
                        var login=detailed?Guid.ParseExact(grant.Device,"N"):Guid.Empty;
                        foreach(var (code,op,reason,request) in failures){
                            if(detailed){
                                if(ReserveReport(new(login,page,request,code,op,reason)))
                                    DesktopTrace.BrowserFailure(page,request,ReportActions[op],ReportReasons[reason],
                                        FailureStages[code/100],FailureAssets[code%100],elapsed);
                                continue;
                            }
                            using var report=interfaceReports.AttemptAcquire();
                            if(!report.IsAcquired)break;
                            var detail=FailureStages[code/100]+" "+FailureAssets[code%100];
                            DesktopTrace.Log("DEBUG",Area,$"{device} reported {detail} during a browser sample.");
                            DesktopTrace.Log("CONTEXT",Area,"Check the affected tab. This browser report does not confirm a server action.");
                            DesktopTrace.Log("ERROR","Interface failure","Browser "+detail);
                        }
                    }
                    for(int i=0;i<12;i+=4){
                        string source=i==0?"Performance":i==4?"Navigation":"Browser";
                        if(totals[i]>0)DesktopTrace.Log("DEBUG",Area,$"{device} reported {totals[i]} {source} diagnostic events.");
                        if(totals[i+1]>0)DesktopTrace.Log("CONTEXT",Area,$"{device} recorded {totals[i+1]} {source} activity updates on the client.");
                        if(totals[i+2]>0)DesktopTrace.Log("ERROR",Area,$"{device} reported {totals[i+2]} {source} errors. Check the affected browser tab before retrying.");
                        if(totals[i+3]>0)DesktopTrace.Log("PERF",Area,$"{device} recorded {totals[i+3]} {source} timings.");
                    }
                    DesktopTrace.Log("PERF",Area,$"{device} reported {missed} of {frames} intervals over 16.67 ms. Longest interval",peak);
                }
                DesktopTrace.Log("PERF",Area,$"Browser sample for {grant.Username} device {grant.Device}: {frames} frames in {elapsed} ms, {slow} intervals over 20 ms.");
                if(inputCount>0)DesktopTrace.Log("PERF",Area,$"Browser device {grant.Device} reported {inputCount} input events at the 16 ms reporting threshold, p95 {inputP95} ms to paint.");
                r.StatusCode=204;return;
            }
            if(path=="/api/config"){
                action="config";
                prefix=Read("prefix");
                if(!grant.CanUse("config",prefix)||ConfigWorker==null){r.StatusCode=403;return;}
                using var permit=edits.AttemptAcquire();
                if(!permit.IsAcquired){r.StatusCode=429;return;}
                var op=Read("op");
                if(op is not ("list" or "read" or "save")||prefix.Length is <1 or >32||
                    !prefix.All(ch=>char.IsAsciiLetterOrDigit(ch)||ch is '_' or '-'))throw new JsonException();
                cancel.CancelAfter(TimeSpan.FromSeconds(90));
                bool Current()=>disposed==0&&!cancel.IsCancellationRequested&&accounts.Resolve(token)?.CanUse("config",prefix)==true;
                var audit=$"{grant.Username} device {grant.Device} · {prefix} · config {op}";
                if(op=="save")Track("config",op,prefix);
                DesktopTrace.Log("DEBUG",requestArea,audit+" requested.");
                try{
                    var resultView=await ConfigView(op,prefix,body,Read,Current,cancel.Token,grant.Username);
                    if(!Current()){r.StatusCode=401;return;}
                    DesktopTrace.Log("CONTEXT",requestArea,audit+" completed.");
                    await r.WriteAsJsonAsync(resultView,cancel.Token);
                }catch(OperationCanceledException) when(!cancel.IsCancellationRequested&&!Current()){
                    r.StatusCode=401;
                }catch(InvalidDataException){
                    if(!Current()){r.StatusCode=401;return;}
                    DesktopTrace.Log("ERROR",requestArea,audit+" rejected. Refresh the profile and file before retrying.");
                    LinkFailure();
                    r.StatusCode=409;
                }
                return;
            }
            if(path=="/api/action"){
                using var permit=actions.AttemptAcquire();
                if(!permit.IsAcquired){r.StatusCode=429;return;}
                var requested=Read("action");prefix=Read("prefix");revision=Read("revision");
                if(count!=3||requested is not ("start" or "stop" or "restart")||
                    prefix.Length is <1 or >32||!prefix.All(ch=>char.IsAsciiLetterOrDigit(ch)||ch is '_' or '-')||
                    !Guid.TryParseExact(revision,"N",out _)||revision.Length!=32)throw new JsonException();
                action=requested;
                if(!grant.Allows(action,prefix)){
                    DesktopTrace.Log("WARN",Area,$"{grant.Username} device {grant.Device} denied {action} on {prefix}.");
                    r.StatusCode=403;return;
                }
                DesktopTrace.Log("DEBUG",Area,$"{grant.Username} device {grant.Device} authorized {action} on {prefix}.");
            }else if(path!="/api/status"||count!=0)throw new JsonException();
            // A queued action can outlive dispatch. Preserve the listener and
            // account checks after acknowledgement, and cancel an outstanding
            // request if the browser disconnects or the request times out.
            var requestToken=cancel.Token;
            bool Active()=>disposed==0&&!lifetime.IsCancellationRequested&&!requestToken.IsCancellationRequested&&
                (action=="status"?accounts.Resolve(token)!=null:accounts.StillAllowed(token,action,prefix));
            requestToken.ThrowIfCancellationRequested();
            var json=await dispatch(action,prefix,revision,grant,Active).WaitAsync(requestToken);
            requestToken.ThrowIfCancellationRequested();
            if(!Active()){r.StatusCode=401;return;}
            using var reply=JsonDocument.Parse(json);
            var result=reply.RootElement;
            if(!result.TryGetProperty("ok",out var ok)||ok.ValueKind!=JsonValueKind.True){
                DesktopTrace.Log("CONTEXT",Area,$"{grant.Username} device {grant.Device} could not queue {action} on {prefix}. Refresh before retrying.");
                await r.WriteAsJsonAsync(new{ok=false,error="Server state changed or the request expired. Refresh before retrying."},cancel.Token);
                return;
            }
            if(action=="status"){
                var reader=accounts.JournalReader(token,grant);
                var unread=reader==null?0:JournalUnread?.Invoke(reader)??0;
                var status=Filter(result,grant,ProgramNotices,unread,HostSettings);
                if(reader!=null?disposed!=0||cancel.IsCancellationRequested||accounts.JournalReader(token,grant)!=reader:!Active()){
                    r.StatusCode=401;return;
                }
                await r.WriteAsJsonAsync(status,cancel.Token);
            }
            else{
                DesktopTrace.Log("CONTEXT",Area,$"{grant.Username} device {grant.Device} queued {action} for {prefix}.");
                await r.WriteAsJsonAsync(new{ok=true,message="Queued. Check the server status for completion."},cancel.Token);
            }
        }catch(JsonException){r.StatusCode=400;}
        catch(LanAccountException){r.StatusCode=401;}
        catch(Microsoft.AspNetCore.Http.BadHttpRequestException e){r.StatusCode=e.StatusCode;}
        catch(Exception e){
            if(!r.HasStarted){
                r.StatusCode=e is OperationCanceledException?504:503;
                if(!c.RequestAborted.IsCancellationRequested&&path=="/api/workspace")r.Headers["X-ECC-Reported"]="1";
            }
            if(!c.RequestAborted.IsCancellationRequested)DesktopTrace.Log("ERROR",requestArea,"Browser request interrupted ("+e.GetType().Name+"). Check the current server state before retrying.");
        }finally{
            lock(handoffGate)inFlight--;
            var ms=Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            if(action!="status"||ms>250)DesktopTrace.Log("PERF",requestArea,"Browser "+action+" request",ms);
        }
    }
    private static Dictionary<string,JsonElement> Pick(JsonElement source,params string[] fields){
        var output=new Dictionary<string,JsonElement>();
        foreach(var key in fields)
            if(source.TryGetProperty(key,out var v)&&v.ValueKind is not (JsonValueKind.Object or JsonValueKind.Array))output[key]=v;
        return output;
    }
    // Only generated gameplay fields cross HTTPS. Never accept a path, raw document
    // or arbitrary generated entry from a client, even for an owner.
    private async Task<object> ConfigView(string op,string prefix,JsonElement body,Func<string,string> read,Func<bool> current,CancellationToken ct,string lanActor){
        string Hash(string key){
            var value=read(key);
            return value.Length==64&&value.All(char.IsAsciiHexDigit)?value:throw new JsonException();
        }
        var profileRevision=Hash("profileRevision");
        async Task<JsonElement> Call(string method,object payload){
            if(!current())throw new OperationCanceledException();
            using var json=JsonDocument.Parse(await ConfigWorker!(method,JsonSerializer.Serialize(payload),current,ct));
            if(!json.RootElement.GetProperty("ok").GetBoolean())throw new InvalidDataException();
            return json.RootElement.GetProperty(method=="List"?"files":"document").Clone();
        }
        if(op=="list"){
            var files=await Call("List",new{prefix,profileRevision});
            return new{ok=true,files=files.EnumerateArray().Select(f=>Pick(f,"fileId","name")).ToArray()};
        }
        var fileId=Hash("fileId");
        var doc=await Call("Read",new{prefix,profileRevision,fileId});
        var revision=doc.GetProperty("revision").GetString();
        if(op=="save"&&revision!=Hash("revision"))throw new InvalidDataException();
        var text=doc.GetProperty("text").GetString();
        var parsed=await Call("Parse",new{prefix,profileRevision,fileId,revision,text,changes=Array.Empty<object>()});
        static bool Safe(string key,string value)=>key.ToLowerInvariant() switch {
            "pvp" or "allow-flight" or "spawn-monsters" or "spawn-animals" or "friendlyfire" or "pauseempty"
                or "hardcore" or "allow-nether" or "spawn-npcs" or "generate-structures" or "force-gamemode"
                or "announce-player-achievements" or "sync-chunk-writes" or "hide-online-players"
                or "globalchat" or "showusernames" or "displayfirstname" or "playerrespawnwithself"
                or "playerrespawnwithother" or "sleepallowed" or "sleepneeded" or "allowdestructionbysledgehammer"
                or "benablepvp" or "benablefriendlyfire" or "benablefasttravel" or "bisstartlocationselectbytemplate"
                or "benableinvaderenemy" or "allowpvp" or "allowfalldamage" or "pausewhennoplayers"
                =>value.ToLowerInvariant() is "true" or "false",
            "max-players" or "maxplayers" or "view-distance" or "simulation-distance" or "serverplayermaxnum"
                or "maxviewradius" or "servermaxplayercount" or "maxplayercount" or "daynightlength" or "daylighthours"
                =>value.Length is >0 and <=5&&value.All(char.IsAsciiDigit)&&int.Parse(value) is >0 and <=65535,
            "spawn-protection" or "player-idle-timeout" or "max-chained-neighbor-updates" or "saveeveryminutes"
                or "minutesperpage" or "lootrespawn" or "gamedifficulty" or "bloodmoonfrequency" or "bloodmoonrange"
                =>value.Length is >0 and <=7&&value.All(char.IsAsciiDigit),
            "daytimespeedrate" or "nighttimespeedrate" or "exprate" or "palcapturerate" or "palspawnnumrate"
                or "workspeedrate" or "collectiondroprate" or "enemydroprate" or "itemweightlimitfactor"
                =>value.Length<=12&&decimal.TryParse(value,System.Globalization.NumberStyles.AllowDecimalPoint,
                    System.Globalization.CultureInfo.InvariantCulture,out var rate)&&rate is >=0 and <=1000,
            "difficulty"=>value.ToLowerInvariant() is "peaceful" or "easy" or "normal" or "hard" or "none" or "casual",
            "gamemode"=>value.ToLowerInvariant() is "survival" or "creative" or "adventure" or "spectator" or "default" or "exploration",
            _=>false
        };
        var fields=parsed.GetProperty("fields").EnumerateArray().Select(f=>new{
            id=f.GetProperty("id").GetString()!,key=f.GetProperty("key").GetString()!,value=f.GetProperty("value").GetString()!
        }).Where(f=>Safe(f.key,f.value)).ToArray();
        if(op=="read")return new{ok=true,revision,fields};
        var changes=new List<object>();
        var seen=new HashSet<string>();
        void Change(string id,string value){
            if(!seen.Add(id)||!fields.Any(f=>f.id==id&&Safe(f.key,value)))throw new InvalidDataException();
            changes.Add(new{id,value});
        }
        if(body.TryGetProperty("changes",out var batch)){
            if(batch.ValueKind!=JsonValueKind.Array||batch.GetArrayLength() is <1 or >100)throw new JsonException();
            foreach(var entry in batch.EnumerateArray()){
                if(entry.ValueKind!=JsonValueKind.Object||!entry.TryGetProperty("id",out var id)||!entry.TryGetProperty("value",out var val)
                    ||id.ValueKind!=JsonValueKind.String||val.ValueKind!=JsonValueKind.String)throw new JsonException();
                Change(id.GetString()!,val.GetString()!);
            }
        }else Change(read("id"),read("value"));
        var saved=await Call("Save",new{prefix,profileRevision,fileId,revision,text,changes,lanActor});
        if(!saved.TryGetProperty("revision",out var stamp)||stamp.ValueKind!=JsonValueKind.String||
           stamp.GetString() is not {Length:64} digest||!digest.All(char.IsAsciiHexDigit))throw new InvalidDataException();
        ConfigSaved?.Invoke(prefix);
        return new{ok=true,revision=stamp};
    }
    // Only numeric telemetry and public hardware labels leave the host. Never
    // forward native sensor diagnostics, process identities or volume paths.
    private static object HostBoard(JsonElement metrics,bool fleet){
        static Dictionary<string,JsonElement> Disk(JsonElement disk)=>
            Pick(disk,"drive","total","free","busy","read","write","mediaType","busType");
        var result=Pick(metrics,"cpu","ram","gpu");
        // Only the fleet owner can see integration indicators. Never forward
        // a model, provider URL, credential or diagnostic as a status label.
        if(fleet){
            if(metrics.TryGetProperty("bot",out var bot)&&bot.ValueKind==JsonValueKind.String&&
                bot.GetString() is "online" or "offline" or "retrying")result["bot"]=bot;
            if(metrics.TryGetProperty("localAi",out var ai)&&ai.ValueKind==JsonValueKind.String&&
                ai.GetString() is "hermes" or "local")result["localAi"]=ai;
        }
        var samples=new List<object>(10);
        if(metrics.TryGetProperty("samples",out var recent)&&recent.ValueKind==JsonValueKind.Array){
            foreach(var point in recent.EnumerateArray().TakeLast(10)){
                if(!point.TryGetProperty("host",out var h)||h.ValueKind!=JsonValueKind.Object||
                   !point.TryGetProperty("time",out var stamp)||!stamp.TryGetInt64(out var time))continue;
                var host=Pick(h,"cpu","cpuName","cpuTemp","ram","ramTotal","ramSpeedMts","ramType","ramSpeedSource","ramTimings","ramAvailable","gpu","gpuName","gpuTemp",
                    "gpuClockMhz","vram","vramTotal","vramClockMhz","networkIn","networkOut");
                if(h.TryGetProperty("hardwareAgeMs",out var age)&&age.ValueKind==JsonValueKind.Number&&
                    age.TryGetDouble(out var elapsed)&&double.IsFinite(elapsed)&&elapsed>=0)host["hardwareAgeMs"]=age;
                if(h.TryGetProperty("cpuTempAgeMs",out var cpuAge)&&cpuAge.ValueKind==JsonValueKind.Number&&
                    cpuAge.TryGetDouble(out var cpuElapsed)&&double.IsFinite(cpuElapsed)&&cpuElapsed>=0)host["cpuTempAgeMs"]=cpuAge;
                if(h.TryGetProperty("hardwareStatus",out var status)&&status.ValueKind==JsonValueKind.String&&
                    status.GetString() is "Fresh" or "Stale" or "Unavailable")host["hardwareStatus"]=status;
                host["disks"]=h.TryGetProperty("disks",out var disks)&&disks.ValueKind==JsonValueKind.Array?
                    JsonSerializer.SerializeToElement(disks.EnumerateArray().Where(d=>d.ValueKind==JsonValueKind.Object).Take(26).Select(Disk)):
                    JsonSerializer.SerializeToElement(Array.Empty<object>());
                var disk=point.TryGetProperty("disk",out var selected)&&selected.ValueKind==JsonValueKind.Object?Disk(selected):null;
                int? players=fleet&&point.TryGetProperty("players",out var count)&&count.ValueKind==JsonValueKind.Number&&
                    count.TryGetInt32(out var n)&&n>=0?n:null;
                if(fleet&&point.TryGetProperty("ai",out var usage)&&usage.ValueKind==JsonValueKind.Object){
                    var summary=new Dictionary<string,JsonElement>();
                    foreach(var key in new[]{"configured","ollama","patch","hermes"})
                        if(usage.TryGetProperty(key,out var flag)&&flag.ValueKind is JsonValueKind.True or JsonValueKind.False)summary[key]=flag;
                    foreach(var key in new[]{"runnerCount","runnerGiB","requestMs","firstTextMs","promptTokens",
                        "outputTokens","cacheReadTokens","cacheWriteTokens","apiCalls"})
                        if(usage.TryGetProperty(key,out var reading)&&reading.ValueKind==JsonValueKind.Number&&
                           reading.TryGetDouble(out var value)&&value is >=0 and <=1e9)summary[key]=reading;
                    samples.Add(new{time,host,disk,players,ai=summary});
                }else samples.Add(new{time,host,disk,players});
            }
        }
        result["samples"]=JsonSerializer.SerializeToElement(samples);
        result["sampledAt"]=JsonSerializer.SerializeToElement(DateTimeOffset.UtcNow.ToUnixTimeMilliseconds());
        return result;
    }
    internal static object Filter(JsonElement snapshot,LanGrant grant,Func<object[]>? programNotices=null,int journalUnread=0,Func<object?>? hostSettings=null){
        var rows=new List<Dictionary<string,JsonElement>>();
        var allowed=new HashSet<string>();
        if(grant.Ecc)foreach(var item in snapshot.GetProperty("servers").EnumerateArray()){
            var prefix=item.GetProperty("prefix").GetString()!;

            if(grant.Allows("logs",prefix))allowed.Add(prefix);
            if(!grant.Allows("status",prefix))continue;
            var row=Pick(item,"prefix","game","gameId","name","online","players","capacity","cpu","ram","uptime","status");
            if(item.TryGetProperty("editionId",out var edition)&&edition.ValueKind==JsonValueKind.String&&
                edition.GetString() is "bed" or "ase" or "asa")row["editionId"]=edition;
            foreach(var key in new[]{"playersObserved","playersUntil","started"})
                if(item.TryGetProperty(key,out var observed)&&observed.ValueKind==JsonValueKind.Number&&
                    observed.TryGetInt64(out var ms)&&ms>0)row[key]=observed;
            if(item.TryGetProperty("history",out var history)&&history.ValueKind==JsonValueKind.Array)
                row["history"]=JsonSerializer.SerializeToElement(history.EnumerateArray().TakeLast(60).Where(h=>
                    h.ValueKind==JsonValueKind.Array&&h.GetArrayLength()==3&&h.EnumerateArray().All(v=>v.ValueKind is JsonValueKind.Number or JsonValueKind.Null)));
            row["canLogs"]=JsonSerializer.SerializeToElement(grant.Allows("logs",prefix));
            var tools=LanGrant.Optional("Operator").Where(k=>grant.CanUse(k,prefix)).ToArray();
            row["tools"]=JsonSerializer.SerializeToElement(tools);
            if(grant.CanUse("config",prefix)&&item.TryGetProperty("configRevision",out var stamp)&&stamp.ValueKind==JsonValueKind.String&&
                stamp.GetString() is {Length:64} hash&&hash.All(char.IsAsciiHexDigit))row["configRevision"]=stamp;
            var actions=new[]{"start","stop","restart"}.Where(a=>grant.Allows(a,prefix)).ToArray();
            row["canControl"]=JsonSerializer.SerializeToElement(actions.Length>0);
            row["allowed"]=JsonSerializer.SerializeToElement(actions);
            // The dispatch ticket never leaves the host. A completion is scoped
            // to the requesting login and its still-authorized verb and profile.
            if(item.TryGetProperty("outcome",out var outcome)&&outcome.ValueKind==JsonValueKind.Object&&
               outcome.TryGetProperty("device",out var device)&&device.ValueKind==JsonValueKind.String&&
               !string.IsNullOrEmpty(grant.Device)&&device.ValueEquals(grant.Device)&&
               outcome.TryGetProperty("action",out var verb)&&verb.ValueKind==JsonValueKind.String&&actions.Contains(verb.GetString())&&
               outcome.TryGetProperty("revision",out var revision)&&revision.ValueKind==JsonValueKind.String&&
               Guid.TryParseExact(revision.GetString(),"N",out var correlation)&&
               outcome.TryGetProperty("state",out var state)&&state.ValueKind==JsonValueKind.String&&
               state.GetString() is "completed" or "cancelled" or "skipped" or "unconfirmed")
                row["outcome"]=JsonSerializer.SerializeToElement(new {action=verb.GetString(),revision=correlation.ToString("N"),state=state.GetString()});
            if((actions.Length>0||tools.Contains("chat")||tools.Contains("verify"))&&
               item.TryGetProperty("revision",out var ticket)&&ticket.ValueKind==JsonValueKind.String&&
               ticket.GetString() is {Length:32} id&&Guid.TryParseExact(id,"N",out _)){
                row["revision"]=ticket;
                foreach(var a in actions){
                    var key="can"+char.ToUpperInvariant(a[0])+a[1..];
                    if(item.TryGetProperty(key,out var value)&&value.ValueKind is JsonValueKind.True or JsonValueKind.False)row[key]=value;
                }
            }
            rows.Add(row);
        }
        var logs=new List<object>();
        var systemLogs=grant.Role=="Owner"&&grant.Actions.Contains("logs");
        if(grant.Ecc&&systemLogs&&programNotices!=null)logs.AddRange(programNotices());
        if(grant.Ecc)foreach(var line in snapshot.GetProperty("logs").EnumerateArray()){
            var source=line.GetProperty("source").GetString();
            if(line.TryGetProperty("system",out _)){
                // Rebuild summaries from counts. Never relay diagnostic or chat text.
                if(!systemLogs||source is not ("Program" or "Discord"))continue;
                if(programNotices!=null&&source=="Program")continue;
                var total=line.GetProperty("total").GetInt32();
                var warnings=line.GetProperty("warnings").GetInt32();
                var errors=line.GetProperty("errors").GetInt32();
                var time=DateTimeOffset.FromUnixTimeSeconds(line.GetProperty("slot").GetInt64()*10).LocalDateTime.ToLongTimeString();
                var slot=line.GetProperty("slot").GetInt64();
                logs.Add(new{id="summary-"+source+"-"+slot,stamp=slot*10000,source,time,level=errors>0?"ERROR":warnings>0?"WARN":"INFO",
                    text=$"{source} activity · Lines {total} · Warnings {warnings} · Errors {errors}"});
            }else if(source!=null&&allowed.Contains(source))logs.Add(Pick(line,"source","level","time","text","id","stamp"));
        }
        var metrics=grant.Ecc&&grant.Role is ("Owner" or "Administrator")?HostBoard(snapshot.GetProperty("metrics"),grant.Role=="Owner"):null;
        var permitted=rows.Select(row=>row["prefix"].GetString()).ToHashSet();
        var operations=grant.Ecc&&snapshot.TryGetProperty("operations",out var ops)&&ops.ValueKind==JsonValueKind.Array?
            ops.EnumerateArray().Where(o=>o.TryGetProperty("prefix",out var p)&&permitted.Contains(p.GetString()))
            .Take(500).Select(o=>new{prefix=o.GetProperty("prefix").GetString(),
                action=o.GetProperty("action").GetString() switch{
                    "Start"=>"Start","Stop"=>"Stop","Restart"=>"Restart","Save"=>"Save","Backup"=>"Backup",_=>"Maintenance"},
                state=o.GetProperty("state").GetString() switch{"Running"=>"Running","Paused"=>"Paused",_=>"Scheduled"},
                next=o.TryGetProperty("next",out var n)&&n.ValueKind==JsonValueKind.Number?n.GetDouble():0}).ToArray():null;
        long? uptimeSec=metrics!=null&&snapshot.TryGetProperty("uptimeSec",out var uptime)&&
            uptime.ValueKind==JsonValueKind.Number&&uptime.TryGetInt64(out var seconds)&&seconds>=0?seconds:null;
        return new {ok=true,sampledAt=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),username=grant.Username,role=grant.Role,servers=rows,logs,metrics,operations,uptimeSec,
            timingSession=TimingSession(grant),journalUnread=systemLogs?Math.Max(0,journalUnread):0,
            hostSettings=grant.Ecc&&grant.Role=="Owner"?hostSettings?.Invoke():null,
            workspaceDevice=grant.Role=="Owner"||grant.Actions.Any(LanGrant.Optional("Operator").Contains)?grant.Device:null,
            ecc=grant.Ecc,canHost=grant.Ecc&&grant.Role=="Owner",canJournal=grant.Ecc&&systemLogs&&programNotices!=null,canManage=grant.CanManage,avatar=grant.Avatar,theme=grant.Theme,compact=grant.Compact,showLogs=systemLogs||allowed.Count>0};
    }
    public async ValueTask DisposeAsync()
    {
        if(Interlocked.Exchange(ref disposed,1)!=0)return;
        WithdrawNames();
        stop.Cancel();

        try{
            if(host!=null){
                using var timeout=new CancellationTokenSource(TimeSpan.FromSeconds(5));
                try{await host.StopAsync(timeout.Token).ConfigureAwait(false);}
                finally{await host.DisposeAsync().ConfigureAwait(false);}
            }
        }finally{
            certificate?.Dispose();
            interfaceReports.Dispose();statusReads.Dispose();assets.Dispose();desktopAssets.Dispose();edits.Dispose();logins.Dispose();requests.Dispose();actions.Dispose();stop.Dispose();
            DesktopTrace.Log("CONTEXT",Area,"Browser control stopped. Shared sessions ended. Remembered devices retain their grants.");
        }
    }
}
