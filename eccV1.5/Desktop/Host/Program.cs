using System.Net;
using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.FileProviders;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Ecc.Desktop;

internal static class Program
{
    internal static string LauncherPath(string root)
    {
        const string name = "Start ECC Preview.exe";
        var packaged = Path.Combine(root, name);
        return File.Exists(packaged) ? packaged : Path.Combine(root, "Desktop", name);
    }

    internal static void PreparePortableRuntime(string root)
    {
        StorageInventory.CheckOwnership(root);
        string temp = Path.Combine(root, "Requirements", "Temp");
        DiagnosticExports.Check(temp);
        Directory.CreateDirectory(temp);
        DiagnosticExports.Check(temp);
        foreach (string key in new[] { "TEMP", "TMP", "TMPDIR" })
        {
            var prior = Environment.GetEnvironmentVariable(key);
            if (string.Equals(prior, temp, StringComparison.OrdinalIgnoreCase)) continue;
            Environment.SetEnvironmentVariable("ECC_ORIGINAL_" + key, prior);
            Environment.SetEnvironmentVariable(key, temp);
        }
        // An inherited override would supersede the explicit per-installation browser profile.
        foreach(string key in new[]{"WEBVIEW2_USER_DATA_FOLDER","WEBVIEW2_BROWSER_EXECUTABLE_FOLDER","WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS","WEBVIEW2_PIPE_FOR_SCRIPT_DEBUGGER"})
            Environment.SetEnvironmentVariable(key,null);
        var cache=Path.Combine(temp,"ModuleAnalysisCache");
        DiagnosticExports.Check(cache);
        Environment.SetEnvironmentVariable("PSModuleAnalysisCachePath",cache);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        bool extracting=args.Length==4 && args[0]=="--extract-update";
        if (!extracting && args.Length != 0 && (args.Length != 2 || args[0] != "--smoke"))
        {
            Console.Error.WriteLine("Usage: Ecc.Desktop.dll [--smoke screenshot.png]");
            return 2;
        }
        try
        {
            var dir = new DirectoryInfo(AppContext.BaseDirectory);
            while (dir.Parent != null && !dir.Name.Equals("Host", StringComparison.OrdinalIgnoreCase)) dir = dir.Parent;
            if (dir.Parent?.Parent == null || !dir.Parent.Name.Equals("Desktop", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Keep this host in ECC's Desktop/Host folder.");
            string root = dir.Parent.Parent.FullName;
            string? screenshot = args.Length == 2 ? StorageInventory.CapturePath(root,args[1]) : null;
            PreparePortableRuntime(root);
            if(extracting)return UpdateHandoff.Extract(root,args[1],args[2],args[3]);
            ApplicationConfiguration.Initialize();
            using var lease=screenshot==null ? UpdateHandoff.OpenHost(root) : null;
            using var trace=new DesktopTrace(root,screenshot!=null);
            using var shell = new DesktopWindow(root, screenshot);
            Application.Run(shell);
            if (shell.Failure != null) throw shell.Failure;
            if(shell.PendingUpdate is {} update){
                if(!shell.Completed || !shell.UpdateShutdownClean)throw new InvalidOperationException("ECC shutdown unconfirmed. Update was cancelled.");
                update.Launch(root);
            }
            else if(shell.RestartRequested){
                var launcher=LauncherPath(root);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(launcher){WorkingDirectory=root,UseShellExecute=true})?.Dispose();
            }
            return shell.Completed ? 0 : 1;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            if (args.Length == 0 && Environment.GetEnvironmentVariable("ECC_PREVIEW_READY") == null)
                MessageBox.Show(ex.Message, "Etherium Command Center", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}

internal sealed partial class DesktopWindow : Form
{
    private readonly string root;
    private readonly string? screenshot;
    private readonly WebView2 view = new() { Dock = DockStyle.Fill, DefaultBackgroundColor = Color.FromArgb(4, 8, 23) };
    private readonly CancellationTokenSource shutdown = new();
    private ProfileChannel? profileChannel;
    private ServerChannel? servers;
    private PerformanceFeed? telemetry;
    public Exception? Failure { get; private set; }
    internal bool UpdateShutdownClean {get;private set;}
    public bool Completed { get; private set; }

    public DesktopWindow(string root, string? screenshot)
    {
        this.root = root;
        this.screenshot = screenshot;
        Text = "Etherium Command Center • eccV1.5 • Desktop Preview";
        Icon? artwork = null;
        try {
            using var source = new Icon(Path.Combine(root, "Config", "Branding", "ECC.ico"));
            artwork = (Icon)source.Clone();
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or OutOfMemoryException or System.ComponentModel.Win32Exception) {
            DesktopTrace.Log("ERROR","Startup","Cannot load ECC.ico. Trying the embedded launcher icon.");
            var launcher = Program.LauncherPath(root);
            if (File.Exists(launcher)) {
                try { artwork = Icon.ExtractAssociatedIcon(launcher); }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException or System.ComponentModel.Win32Exception) {
                    DesktopTrace.Log("ERROR","Startup","Launcher icon unavailable.");
                }
            }
        }
        if (artwork != null) {
            Icon = artwork;
            Disposed += (_, _) => artwork.Dispose();
        } else ShowIcon = false;
        BackColor = view.DefaultBackgroundColor;
        MinimumSize = new Size(880, 640);
        ClientSize = new Size(1584, 960);
        StartPosition = FormStartPosition.CenterScreen;
        if (screenshot == null) {
            WindowState = FormWindowState.Maximized;
            if (Environment.GetEnvironmentVariable("ECC_PREVIEW_READY") != null) Opacity = 0;
        }
        else { ShowInTaskbar = false; Opacity = 0; }
        Controls.Add(view);
        Shown += Start;
        FormClosing += (_, e) => {
            if(screenshot==null && !shutdown.IsCancellationRequested && e.CloseReason==CloseReason.UserClosing){
                e.Cancel=true;
                RequestExit();
                return;
            }
            if (!shutdown.IsCancellationRequested) { e.Cancel = true; shutdown.Cancel(); }
        };
    }

    // HTTP serves static assets only. Profile operations stay inside WebView2.
    private async void Start(object? sender, EventArgs e)
    {
        var timer=System.Diagnostics.Stopwatch.StartNew();
        var token = shutdown.Token;
        try
        {
            if(screenshot==null)session=await Task.Run(()=>new DesktopSession(root),token);
            string web = Path.Combine(root, "Desktop", "Web");
            if (!File.Exists(Path.Combine(web, "index.html"))) throw new FileNotFoundException("Missing Desktop/Web/index.html.");
            using var files = new PhysicalFileProvider(web);
            var builder = WebApplication.CreateEmptyBuilder(new WebApplicationOptions { ContentRootPath = web });
            builder.WebHost.UseKestrel(o => o.Listen(IPAddress.Loopback, 0));
            await using var app = builder.Build();
            app.Use(async (context, next) => {
                var request = context.Request;
                if (request.Host.Host != "127.0.0.1" || request.Host.Port != context.Connection.LocalPort ||
                    request.Method is not ("GET" or "HEAD"))
                {
                    context.Response.StatusCode = 403;
                    return;
                }
                context.Response.Headers.ContentSecurityPolicy = "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: https://images.steamusercontent.com/ugc/ https://steamuserimages-a.akamaihd.net/ugc/ https://shared.fastly.steamstatic.com/ugc/ https://media.forgecdn.net/avatars/ https://mediafilez.forgecdn.net/avatars/ https://files.sp-mod.com/mods/; object-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'";
                context.Response.Headers.XContentTypeOptions = "nosniff";
                context.Response.Headers.CacheControl = "no-store";
                if(await LanConsole.PanelAsset(context))return;
                if (request.Path == "/") request.Path = "/index.html";
                string? brand = request.Path.Value switch {
                    "/branding/patch.png" => "patchy.png",
                    "/branding/logo.png" => "official-ecc-logo.png",
                    _ => null
                };
                if (brand != null)
                {
                    var path = Path.Combine(root, "Config", "Branding", brand);
                    if (!File.Exists(path)) { context.Response.StatusCode = 404; return; }
                    context.Response.ContentType = "image/png";
                    await context.Response.SendFileAsync(path);
                    return;
                }
                await next(context);
            });
            app.UseStaticFiles(new StaticFileOptions { FileProvider = files });
            await app.StartAsync(token);
            try
            {
                var home = new Uri(app.Urls.Single());
                await OpenPage(home, token);
                DesktopTrace.Log("CONTEXT","Startup","The local interface is ready. ECC opened the Dashboard.");
                DesktopTrace.Log("PERF","Startup","Local web host and WebView2 opened the Dashboard",timer.Elapsed.TotalMilliseconds);
                if (screenshot == null)
                {
                    interfaceReady=true;
                    if(restoreBrowserAccess!=null)_=restoreBrowserAccess();
                    StartTray(home);
                    _=LoadUpdateLedger(token);
                    updates?.Start();
                    var signal = Environment.GetEnvironmentVariable("ECC_PREVIEW_READY");
                    if (signal != null)
                    {
                        using var ready = EventWaitHandle.OpenExisting(signal);
                        Opacity = 1;
                        ready.Set();
                    }
                    Completed = true;
                    await Task.Delay(Timeout.Infinite, token);
                }
                else
                {
                    await SmokeTest(screenshot, token);
                    Completed = true;
                }
            }
            finally
            {
                StopTray();
                await StopLanAsync();
                CloseAgentBrowser();
                bool recorded=true;
                try { if(servers!=null)await servers.CloseAsync(); }
                finally { if(telemetry!=null)recorded=await telemetry.CloseAsync(); }
                view.Dispose();
                await app.StopAsync();
                await CompleteSessionAsync(recorded);
            }
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        catch (Exception ex) {
            DesktopTrace.Log("ERROR","Desktop", "Desktop session failed in "+ex.TargetSite?.Name+" ("+ex.GetType().Name+").",timer.Elapsed.TotalMilliseconds);
            Failure = ex;
        }
        finally
        {
            session?.Dispose();
            shutdown.Cancel();
            Close();
            shutdown.Dispose();
        }
    }

    private async Task CompleteSessionAsync(bool recorded)
    {
        if(!recorded){
            // Keep the session marker for recovery and block restart or update handoff.
            Failure=new IOException("REC shutdown was not confirmed. Check recording storage and the last saved session before restarting.");
            DesktopTrace.Log("CONTEXT","Shutdown","REC shutdown was not confirmed. The session remains marked for recovery.");
            return;
        }
        if(exitConfirmed && session!=null && servers?.PausedForRecovery!=true && servers?.LostWorker!=true){
            await Task.Run(session.Complete);
            UpdateShutdownClean=true;
        }
    }

    internal static CoreWebView2EnvironmentOptions DesktopBrowserOptions()
    {
        // Share the desktop renderer with the native frame probe. Other WebView2
        // applications and the separate agent browser keep their own options.
        var useGpu=Environment.GetEnvironmentVariable("ECC_WEBVIEW_GPU")=="1";
        var options=new CoreWebView2EnvironmentOptions();
        if(!useGpu)options.AdditionalBrowserArguments="--disable-gpu";
        DesktopTrace.Log("CONTEXT","Startup",useGpu
            ?"Using the system WebView2 renderer for the desktop."
            :"Requested software rendering for the desktop to avoid first-use GPU stalls.");
        return options;
    }

    private static void PrepareBrowserFolder(string path)
    {
        DiagnosticExports.Check(path);
        Directory.CreateDirectory(path);
        DiagnosticExports.Check(path);
        using var probe=new FileStream(Path.Combine(path,Path.GetRandomFileName()),FileMode.CreateNew,
            FileAccess.Write,FileShare.None,1,FileOptions.DeleteOnClose);
        DiagnosticExports.Verify(probe.SafeFileHandle,probe.Name);
        probe.WriteByte(1);
        probe.Flush(true);
    }

    private static void BindBrowserStorage(CoreWebView2 core,string root,string data)
    {
        // WebView2 can create a partial file even when DownloadStarting cancels.
        // Keep that transient file in the same checked temp tree as the host.
        core.DownloadStarting+=(_,args)=>args.Cancel=true;
        var profile=Path.GetFullPath(core.Profile.ProfilePath);
        if(!profile.StartsWith(data+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))
            throw new IOException("WebView2 opened a profile outside the portable browser folder.");
        DiagnosticExports.Check(profile);
        var folder=Path.Combine(root,"Requirements","Temp","WebView2Downloads");
        PrepareBrowserFolder(folder);
        core.Profile.DefaultDownloadFolderPath=folder;
        var selected=Path.TrimEndingDirectorySeparator(Path.GetFullPath(core.Profile.DefaultDownloadFolderPath));
        if(!string.Equals(folder,selected,StringComparison.OrdinalIgnoreCase))
            throw new IOException("WebView2 did not accept ECC's portable download folder.");
        DiagnosticExports.Check(folder);
    }

    private static async Task<CoreWebView2Environment> PortableBrowser(string runtime,string data,
        CoreWebView2EnvironmentOptions? options,CancellationToken token)
    {
        DiagnosticExports.Check(runtime);
        DiagnosticExports.Check(data);
        // WebView2 checks Windows policies after its environment variables.
        // An override can redirect the profile before the first navigation.
        var executable=Path.GetFileName(Environment.ProcessPath)??throw new IOException();
        foreach(var hive in new[]{Microsoft.Win32.Registry.LocalMachine,Microsoft.Win32.Registry.CurrentUser})
        foreach(var setting in new[]{"UserDataFolder","BrowserExecutableFolder","AdditionalBrowserArguments"}){
            using var policy=hive.OpenSubKey(@"Software\Policies\Microsoft\Edge\WebView2\"+setting);
            if(policy==null)continue;
            foreach(var app in new[]{executable,"Ecc.Desktop","Ecc.Desktop.exe","*"})
                if(policy.GetValue(app) is string value&&!string.IsNullOrWhiteSpace(value))
                    throw new IOException("Windows WebView2 policy overrides ECC browser storage or startup options.");
        }
        // A missing or unwritable profile can silently fall back to LocalAppData
        // even if the environment reports the originally requested folder.
        token.ThrowIfCancellationRequested();
        PrepareBrowserFolder(data);
        PrepareBrowserFolder(Path.Combine(data,"EBWebView"));
        PrepareBrowserFolder(Path.Combine(data,"EBWebView","Default"));
        var environment=await CoreWebView2Environment.CreateAsync(runtime,data,options).WaitAsync(token);
        if(!string.Equals(Path.TrimEndingDirectorySeparator(Path.GetFullPath(environment.UserDataFolder)),data,StringComparison.OrdinalIgnoreCase))
            throw new IOException("WebView2 did not use the portable ECC profile.");
        DiagnosticExports.Check(data);
        return environment;
    }

    private async Task OpenPage(Uri home, CancellationToken token)
    {
        string requirements = Path.Combine(root, "Requirements");
        using var manifest = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(requirements, "Windows-x64.json")));
        string version = manifest.RootElement.GetProperty("Groups").EnumerateArray()
            .Select(group => group.GetProperty("Folder").GetString()!)
            .Single(folder => folder.StartsWith("WebView2/Runtime/", StringComparison.Ordinal));
        if (!Version.TryParse(Path.GetFileName(version), out _)) throw new InvalidDataException("Invalid browser version.");
        string runtime = Path.Combine(requirements, "WebView2", "Runtime", Path.GetFileName(version));
        string data = Path.Combine(root, "Desktop", "Host", "Data", screenshot == null ? "WebView2" : "Smoke");
        var options=DesktopBrowserOptions();
        var environment = await PortableBrowser(runtime,data,options,token);
        await view.EnsureCoreWebView2Async(environment).WaitAsync(token);
        var core = view.CoreWebView2;
        BindBrowserStorage(core,root,data);
        core.Settings.AreHostObjectsAllowed = false;
        if(screenshot==null && UpdateHandoff.HealthFolder is {} folder){
            core.Settings.IsWebMessageEnabled=false;
            var probe=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            void Loaded(object? _,CoreWebView2NavigationCompletedEventArgs e)=>probe.TrySetResult(e.IsSuccess);
            core.NavigationCompleted+=Loaded;
            core.Navigate(home.AbsoluteUri);
            try{
                if(!await probe.Task.WaitAsync(TimeSpan.FromSeconds(20),token) ||
                    await core.ExecuteScriptAsync("!!document.querySelector('#dashboard #fleet') && !!window.openProfileWizard")!="true")
                    throw new InvalidDataException("Updated dashboard could not load.");
                await Task.Run(()=>ConfirmUpdateHealth(folder,token),token);
            }finally{core.NavigationCompleted-=Loaded;}
        }
        core.Settings.IsWebMessageEnabled = screenshot == null;
        if (screenshot == null)
        {
            AttachWindowFrame(core,home,token);
            AttachLan(core,home,token);
            servers=new ServerChannel(root,root,token){BrowserTickets=lanTickets,AgentRecordingStatus=()=>telemetry?.RecordingStatus};
            AttachLifetime(core,home,servers,token);
            AttachSettings(core,home,root,token);
            AttachAgents(core,home,root,token);
            servers.Attach(core,home);
            profileChannel=new ProfileChannel(root,root,token,servers);
            storageInventory.ReadLocations=profileChannel.ReadStorageAsync;
            await profileChannel.Attach(core,home);
            telemetry=new PerformanceFeed(root,core,home);
            servers.History=telemetry.History;
            core.WebMessageReceived += (_,e) => {
                if (!token.IsCancellationRequested && Uri.TryCreate(e.Source,UriKind.Absolute,out var source) &&
                    source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path) &&
                    e.WebMessageAsJson=="\"performance.sensors\"") telemetry?.SetupSensors();
            };
        }
        core.Settings.AreDefaultContextMenusEnabled = false;
        // ECC draws link hints in the shell. Keep external agent browsers independent.
        core.Settings.IsStatusBarEnabled = false;
        core.Settings.AreDevToolsEnabled = false;
        core.NewWindowRequested += async (_, e) => {
            e.Handled = true;
            string url=e.Uri;
            if(screenshot!=null || !e.IsUserInitiated || token.IsCancellationRequested ||
               !Uri.TryCreate(core.Source,UriKind.Absolute,out var page) ||
               page.GetLeftPart(UriPartial.Path)!=home.GetLeftPart(UriPartial.Path) ||
               url is not ("https://github.com/darkjesusmn" or "https://www.nexusmods.com/profile/Darkjesusmn"
                 or "https://soundcloud.com/darkjesusmn" or "https://www.twitch.tv/darkjesusmn"
                 or "https://www.youtube.com/@darkjesusmn" or "https://discord.com/developers/applications"))return;
            var area=url=="https://discord.com/developers/applications"?"Discord":"About";
            var watch=System.Diagnostics.Stopwatch.StartNew();
            DesktopTrace.Log("DEBUG",area,"Approved external link selected.");
            try{
                await Task.Run(()=>System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(url){UseShellExecute=true})?.Dispose(),token);
                DesktopTrace.Log("CONTEXT",area,"Passed the selected link to the default browser.");
            }catch(OperationCanceledException) when(token.IsCancellationRequested){}
            catch(Exception){DesktopTrace.Log("ERROR",area,"Browser launch failed. Copy the link into your browser.");}
            finally{DesktopTrace.Log("PERF",area,"Browser handoff",watch.Elapsed.TotalMilliseconds);}
        };
        core.PermissionRequested += (_, e) => e.State = CoreWebView2PermissionState.Deny;
        core.NavigationStarting += (_, e) => {
            if (!Uri.TryCreate(e.Uri, UriKind.Absolute, out var page) || page.GetLeftPart(UriPartial.Authority) != home.GetLeftPart(UriPartial.Authority))
                e.Cancel = true;
        };
        var ready = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        core.NavigationCompleted += (_, e) => {
            if (e.IsSuccess) ready.TrySetResult();
            else ready.TrySetException(new InvalidOperationException($"WebView2 navigation failed: {e.WebErrorStatus}"));
        };
        if (screenshot != null)
        {
            ClientSize = new Size(1584, 960);
            view.ZoomFactor = 96d / DeviceDpi;
            await core.AddScriptToExecuteOnDocumentCreatedAsync("""
                window.eccErrors = [];
                addEventListener("error",e => {
                    if (e.target?.id === 'shellPatch' && e.target.src === location.origin+'/branding/patch.png') return;
                    eccErrors.push(e.message || e.target.src || e.target.href || "Resource error");
                },true);
                addEventListener("unhandledrejection",e => eccErrors.push(String(e.reason)));
                """);
        }
        core.Navigate(home.AbsoluteUri);
        await ready.Task.WaitAsync(TimeSpan.FromSeconds(30), token);
        if (await core.ExecuteScriptAsync("!!document.querySelector('#dashboard #fleet') && !!document.querySelector('nav [aria-current]') && !!window.openProfileWizard") != "true")
            throw new InvalidDataException("The ECC desktop did not initialize. Check Desktop/Web.");
        if (screenshot == null)
        {
            // Start the first composited desktop paint behind the existing
            // splash, concurrently with profile IO. Never cover an exposed UI.
            if(Opacity==0)await PrepareDesktopSurface(core,token);
            await WaitForPage("typeof window.eccProfilesLoaded==='boolean'", token);
        }
        AttachResizeSurface(core);
        Console.WriteLine($"Local host {home} • WebView2 {environment.BrowserVersionString}");
    }

    private void AttachResizeSurface(CoreWebView2 core)
    {
        // The child HWND is clipped by the form. During a drag keep a bounded
        // backing surface and resize the page inside it, then restore 1:1 bounds.
        var settle=new System.Windows.Forms.Timer {Interval=140};
        int changes=0,allocations=0;
        Size last=Size.Empty;
        double work=0,peak=0;
        Rectangle Surface(){
            int top=WindowState==FormWindowState.Normal?Math.Min(topGrip,ClientSize.Height):0;
            return new Rectangle(0,top,ClientSize.Width,ClientSize.Height-top);
        }
        view.Dock=DockStyle.None;
        view.Bounds=Surface();
        void Publish(bool reset){
            try{
                if(!core.Settings.IsWebMessageEnabled)return;
                core.PostWebMessageAsJson(JsonSerializer.Serialize(new {
                    type="desktop.viewport",
                    width=reset?100:100d*ClientSize.Width/view.Width,
                    height=reset?100:100d*Surface().Height/view.Height
                }));
            }catch(Exception ex) when(ex is InvalidOperationException or System.Runtime.InteropServices.COMException){
                view.Bounds=Surface();
                DesktopTrace.Log("ERROR","Window resize","WebView did not accept the viewport update. Restored exact bounds ("+ex.GetType().Name+").");
            }
        }
        void Finish(object? sender,EventArgs args){
            settle.Stop();
            if(view.IsDisposed||WindowState==FormWindowState.Minimized)return;
            view.Bounds=Surface();
            if(changes==0)return;
            Publish(true);
            DesktopTrace.Log("PERF","Window resize",
                $"{changes} size changes, {allocations} intermediate WebView resizes. Slowest dispatch {peak:F1} ms. Total dispatch",work);
            changes=allocations=0;
            work=peak=0;
        }
        void ResizePage(object? sender,EventArgs args){
            if(view.IsDisposed||shutdown.IsCancellationRequested||WindowState==FormWindowState.Minimized||ClientSize.Width<=0||ClientSize.Height<=0)return;
            if(WindowState!=FormWindowState.Normal||agentPanel!=null||(screenshot!=null&&!core.Settings.IsWebMessageEnabled)){
                Finish(sender,args);
                return;
            }
            var surface=Surface();
            if(view.Top!=surface.Top)view.Top=surface.Top;
            if(changes>0&&last==surface.Size)return;
            last=surface.Size;
            var clock=System.Diagnostics.Stopwatch.StartNew();
            settle.Stop();
            changes++;
            // A single restore should resize once. Reserve extra space only for a continuing drag.
            int Fit(int requested,int actual,int margin) =>
                requested>actual||actual-requested>margin*4 ? requested+(changes>1?margin:0) : actual;
            var size=new Size(Fit(ClientSize.Width,view.Width,96),Fit(surface.Height,view.Height,56));
            if(size!=view.Size){view.Size=size;allocations++;}
            Publish(false);
            settle.Start();
            work+=clock.Elapsed.TotalMilliseconds;
            peak=Math.Max(peak,clock.Elapsed.TotalMilliseconds);
        }
        ClientSizeChanged+=ResizePage;
        ResizeEnd+=Finish;
        settle.Tick+=Finish;
        view.Disposed+=(_,_)=>{
            ClientSizeChanged-=ResizePage;
            ResizeEnd-=Finish;
            settle.Dispose();
        };
    }

    private async Task PrepareDesktopSurface(CoreWebView2 core,CancellationToken token)
    {
        var clock=System.Diagnostics.Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG","Startup","Preparing the desktop surface behind the startup splash.");
        await core.ExecuteScriptAsync("""
            (()=>{
              const surface=document.getElementById('desk')
              if(!surface?.hidden||surface.inert)return
              surface.inert=true
              surface.dataset.startupPaint='1'
              const style=document.createElement('style')
              style.id='ecc-initial-paint'
              style.textContent='#desk[hidden]{display:block!important;position:fixed;inset:0;pointer-events:none}'
              document.head.append(style)
              let frames=0
              function paint(){
                if(!style.isConnected)return
                if(++frames>=6)style.remove()
                else requestAnimationFrame(paint)
              }
              requestAnimationFrame(paint)
            })()
            """).WaitAsync(token);
        try{
            while(clock.ElapsedMilliseconds<1500){
                await Task.Delay(40,token);
                if(await core.ExecuteScriptAsync("!!document.getElementById('ecc-initial-paint')").WaitAsync(token)=="false")return;
            }
            DesktopTrace.Log("WARN","Startup","Desktop prepaint exceeded its time allowance. Continuing with normal rendering.");
        }finally{
            await core.ExecuteScriptAsync("""
                (()=>{
                  document.getElementById('ecc-initial-paint')?.remove()
                  const surface=document.querySelector('#desk[data-startup-paint]')
                  if(surface){surface.inert=false;delete surface.dataset.startupPaint}
                })()
                """).WaitAsync(token);
            DesktopTrace.Log("PERF","Startup","First desktop paint preparation during profile loading",clock.Elapsed.TotalMilliseconds);
        }
    }

    private async Task WaitForPage(string condition, CancellationToken token, [System.Runtime.CompilerServices.CallerLineNumber] int line = 0)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(TimeSpan.FromSeconds(75));
        try
        {
            while (await view.CoreWebView2.ExecuteScriptAsync(condition).WaitAsync(deadline.Token) != "true")
                await Task.Delay(100, deadline.Token);
        }
        catch (OperationCanceledException) when (!token.IsCancellationRequested)
        {
            throw new TimeoutException($"Desktop walkthrough timed out at Program.cs line {line}.");
        }
    }

    private async Task CheckProfileEdit(string editor, object fields, CancellationToken token)
    {
        var core = view.CoreWebView2;
        var started = await core.ExecuteScriptAsync("""
            ((name,fields)=>{
              const profile=profiles[0]
              if(desk.hidden)switchDesktop(profile)
              bringTool(name)
              const panel=document.querySelector('[data-name="'+name+'"] .eccEditor')
              for(const [key,value] of Object.entries(fields)){
                const input=panel.querySelector('[data-key="'+key+'"]')
                if(!input||input.disabled||input.readOnly)return false
                input.value=value
                input.dispatchEvent(new Event('input',{bubbles:true}))
              }
              panel.querySelector('[data-action=save]').click()
              return !!profile.editor.saving
            })
            """ + "(" + JsonSerializer.Serialize(editor) + "," + JsonSerializer.Serialize(fields) + ")");
        if(started!="true")throw new InvalidOperationException(editor+" did not submit: "+await core.ExecuteScriptAsync("[eccErrors,...Array.from(document.querySelectorAll('.eccEditor output'),o=>o.textContent)]"));
        await WaitForPage("!profiles[0].editor.saving",token);
        var matches=await core.ExecuteScriptAsync("!eccErrors.length && Object.entries("+JsonSerializer.Serialize(fields)+").every(([k,v])=>String(profiles[0].editor.s[k])===String(v))");
        if(matches!="true")throw new InvalidOperationException(editor+" save failed: "+await core.ExecuteScriptAsync("[eccErrors,...Array.from(document.querySelectorAll('.eccEditor output'),o=>o.textContent)]"));
    }

    private async Task CheckConfigEditor(string game, string original, string images, CancellationToken token)
    {
        var core=view.CoreWebView2;
        await core.ExecuteScriptAsync("""
            switchDesktop(profiles[0])
            bringTool('Config Editor')
            window.cfgTestFile=name=>Array.from(document.querySelectorAll('.nativeCfg .cfgFile')).find(b=>b.querySelector('span')?.textContent===name)
            """);
        await WaitForPage("!!cfgTestFile('server.properties') || eccErrors.length>0",token);
        if(await core.ExecuteScriptAsync("!!cfgTestFile('whitelist.json') && !eccErrors.length")!="true")
            throw new InvalidOperationException("Config Explorer did not find both files.");
        await core.ExecuteScriptAsync("cfgTestFile('server.properties').click()");
        await WaitForPage("!!document.querySelector('.nativeCfg textarea')",token);
        if(await core.ExecuteScriptAsync("""
            (()=>{
              const area=document.querySelector('.nativeCfg textarea'),win=area.closest('.window')
              const shortcut=shortcuts['Config Editor']
              const initial=area.value
              for(let i=0;i<12;i++){
                win.querySelector('[data-tip="Minimize"]').click()
                if(!win.hidden||shortcut.dataset.state!=='minimized')return false
                shortcut.click()
                if(win.hidden||area!==win.querySelector('textarea')||!area.isConnected||area.value!==initial)return false
              }
              return shortcut.dataset.state==='open'&&!eccErrors.length
            })()
            """)!="true")throw new InvalidOperationException("Minimized Config Editor state was lost.");
        var priorZoom=view.ZoomFactor;
        try {
            foreach(var scale in new[]{100,125,150,200}){
                view.ZoomFactor=scale/100d;
                await Task.Delay(280,token);
                await using var image=StorageInventory.OpenCapture(root,Path.Combine(images,$"Desktop-Zoom-{scale}.png"));
                await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png,image).WaitAsync(token);
            }
        } finally { view.ZoomFactor=priorZoom; }
        Console.WriteLine("Desktop tools passed: twelve minimize and restore cycles. Captured four browser zoom levels.");
        await Task.Delay(300,token);
        await using(var capture=StorageInventory.OpenCapture(root,Path.Combine(images,"Config-Editor-WebView2.png")))
            await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png,capture).WaitAsync(token);
        var submitted=await core.ExecuteScriptAsync("""
            (()=>{
              const area=document.querySelector('.nativeCfg textarea')
              if(!area.value.includes('Café'))return false
              area.value=area.value.replace('max-players=37','max-players=44')
              area.dispatchEvent(new Event('input',{bubbles:true}))
              area.dispatchEvent(new KeyboardEvent('keydown',{key:'s',ctrlKey:true,bubbles:true,cancelable:true}))
              return true
            })()
            """);
        if(submitted!="true")throw new InvalidOperationException("Config read failed.");
        await WaitForPage("/^(Saved to disk|Save failed)/.test(document.querySelector('.nativeCfg output')?.textContent||'')",token);
        if(await core.ExecuteScriptAsync("document.querySelector('.nativeCfg output').textContent.startsWith('Saved to disk')")!="true")
            throw new InvalidOperationException("Config save failed: "+await core.ExecuteScriptAsync("document.querySelector('.nativeCfg output').textContent"));
        var file=Path.Combine(game,"server.properties");
        var backups=Directory.GetFiles(game,"server.properties.*.bak");
        var encoding=new System.Text.UTF8Encoding(true);
        if(!File.ReadAllBytes(file).SequenceEqual(encoding.GetPreamble().Concat(encoding.GetBytes(original.Replace("max-players=37","max-players=44")))) ||
           backups.Length!=0 ||
           File.ReadAllText(Path.Combine(game,"whitelist.json"))!="[]" ||
           await core.ExecuteScriptAsync("!eccErrors.length && document.querySelector('.nativeCfg output').textContent.startsWith('Saved')")!="true")
            throw new InvalidOperationException("Config disk, server file ownership or editor mismatch.");
        await core.ExecuteScriptAsync("document.querySelector('.nativeCfg [data-action=fields]').click()");
        await WaitForPage("document.querySelector('.nativeCfg [data-action=fields]').getAttribute('aria-pressed')==='true'||document.querySelector('.nativeCfg output').textContent.includes('failed')",token);
        if(await core.ExecuteScriptAsync("document.querySelector('.nativeCfg [data-action=fields]').getAttribute('aria-pressed')==='true'")!="true")
            throw new InvalidOperationException("Generated config view failed.");
        var large=Path.Combine(game,"whitelist.json");
        var data="[\n"+string.Join(",\n",Enumerable.Range(0,5000).Select(i=>"{\"name\":\"TestPlayer"+i+"\"}"))+"\n]";
        File.WriteAllText(large,data);
        await core.ExecuteScriptAsync("cfgTestFile('whitelist.json').click()");
        await WaitForPage("document.querySelector('.nativeCfg textarea')?.value.includes('TestPlayer0')",token);
        await core.ExecuteScriptAsync("document.querySelector('.nativeCfg .edfind input').value='TestPlayer4999';document.querySelector('.nativeCfg [data-action=next]').click()");
        if(await core.ExecuteScriptAsync("document.querySelector('.nativeCfg textarea').value.includes('TestPlayer4999')")!="true")throw new Exception("Large file search failed.");
        await core.ExecuteScriptAsync("""
            (()=>{
              const area=document.querySelector('.nativeCfg textarea')
              area.value=area.value.replace('TestPlayer4999','Edited4999')
              area.dispatchEvent(new Event('input',{bubbles:true}))
              document.querySelector('.nativeCfg [data-action=save]').click()
            })()
            """);
        await WaitForPage("/^(Saved to disk|Save failed)/.test(document.querySelector('.nativeCfg output')?.textContent||'')",token);
        if(File.ReadAllText(large)!=data.Replace("TestPlayer4999","Edited4999"))throw new Exception("Large config round trip failed.");
        Console.WriteLine("Large raw config passed with 5,000 rows.");
        Console.WriteLine("Config Editor passed: Explorer, Unicode read, Ctrl+S, BOM, CRLF, no server backup, adjacent file unchanged.");
    }

    private async Task CheckLiveLogs(string folder,int pid,CancellationToken token)
    {
        var core=view.CoreWebView2;
        await core.ExecuteScriptAsync("showLogs(sim.name)");
        await WaitForPage("document.querySelector('#feed').textContent.includes('Fixture online "+pid+"')",token);
        foreach(var (mode,text,expected) in new[]{("chat","hello from ECC","say hello from ECC"),("command","list","list"),("command","burst-test","burst-test")})
        {
            var submitted=await core.ExecuteScriptAsync("""
                ((mode,text)=>{
                  const select=document.querySelector('#sendMode'), input=document.querySelector('#message')
                  select.value=mode
                  select.dispatchEvent(new Event('change',{bubbles:true}))
                  input.value=text
                  input.dispatchEvent(new Event('input',{bubbles:true}))
                  const send=document.querySelector('#send')
                  if(send.disabled)return false
                  send.click()
                  return true
                })
                """+"("+JsonSerializer.Serialize(mode)+","+JsonSerializer.Serialize(text)+")");
            if(submitted!="true")throw new InvalidOperationException("Live Logs composer unavailable: "+mode);
            if(mode=="command"){
                await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=send]')",token);
                if(await core.ExecuteScriptAsync("(()=>{const d=document.querySelector('.patch-decision[open]');if(!d.innerText.includes('[FIX]')||!d.innerText.includes('"+text+"'))return false;d.querySelector('button[value=send]').click();return true})()")!="true")
                    throw new InvalidOperationException("Command confirmation did not match the fixture.");
            }
            await WaitForPage("document.querySelector('#message').value==='' && document.querySelector('#feed').textContent.includes('Fixture received "+expected+"')",token);
        }
        await WaitForPage("document.querySelector('#feed').textContent.includes('Burst row 239')",token);
        if(await core.ExecuteScriptAsync("new Set(Array.from(document.querySelectorAll('#feed .entry span'),el=>el.textContent).filter(s=>s.includes('Burst row '))).size===240")!="true")
            throw new InvalidOperationException("Live Logs missed a burst row.");
        await core.ExecuteScriptAsync("""
            window.staleRejected=false
            serverRequest('send',{...sim,pid:0},{mode:'command',text:'stale-test'}).then(
              ()=>window.staleRejected='delivered',()=>window.staleRejected='rejected')
            """);
        await WaitForPage("!!window.staleRejected",token);
        if(await core.ExecuteScriptAsync("window.staleRejected==='rejected'")!="true" ||
            !File.ReadAllLines(Path.Combine(folder,pid+".events")).SequenceEqual(new[]{"boot fixture-argument","say hello from ECC","list","burst-test"}))
            throw new InvalidOperationException("Unexpected input delivered by Live Logs.");
        await core.ExecuteScriptAsync("showLogs('Program')");
        if(await core.ExecuteScriptAsync("document.querySelector('#composer').hidden && !eccErrors.length")!="true")
            throw new InvalidOperationException("Program log must remain read-only.");
        Console.WriteLine("Live Logs passed: real output, chat, command, 240-row burst, stale rejection and read-only Program.");
        await core.ExecuteScriptAsync("bringTool('Server Commands')");
        await WaitForPage("!!document.querySelector('.gt-native:not([inert]) .gt-command-line')",token);
        var sent=await core.ExecuteScriptAsync("""
            (()=>{
              const line=document.querySelector('.gt-native .gt-command-line')
              line.value='fixture-info'
              line.dispatchEvent(new Event('input',{bubbles:true}))
              document.querySelector('.gt-native .gt-command-send').click()
              const button=document.querySelector('.gt-native .gt-prompt .primary')
              if(!button)return false
              button.click()
              return true
            })()
            """);
        if(sent!="true")throw new InvalidOperationException("Missing command confirmation.");
        await WaitForPage("document.querySelector('.gt-native:not([inert]) output.gt-status')?.textContent.length>0",token);
        if(await core.ExecuteScriptAsync("!eccErrors.length && document.querySelector('.gt-native output.gt-status').textContent.startsWith('STDIN adapter returned.') && document.querySelector('.gt-native output.gt-status').textContent.includes('acknowledgement unconfirmed')")!="true" ||
           File.ReadAllLines(Path.Combine(folder,pid+".events")).Count(line=>line=="fixture-info")!=1)
            throw new InvalidOperationException("Server Commands failed: "+await core.ExecuteScriptAsync("[eccErrors,document.querySelector('.gt-native output.gt-status')?.textContent]"));
        Console.WriteLine("Server Commands passed: reviewed command delivered once to the selected console.");
        await core.ExecuteScriptAsync("openTool('Server Commands');bringTool('Connection Checks')");
        foreach(var check in new[]{"PID","STDIN"}){
            var clicked=await core.ExecuteScriptAsync("(()=>{const b=[...document.querySelectorAll('.gt-native button')].find(b=>b.textContent==='Check "+check+"');if(!b||b.disabled)return false;b.click();return true})()");
            if(clicked!="true")throw new InvalidOperationException("Missing transport check "+check);
            await WaitForPage("!!document.querySelector('.gt-native:not([inert]) output.gt-status')",token);
            if(await core.ExecuteScriptAsync("document.querySelector('.gt-native output.gt-status').textContent.includes('untested') && !eccErrors.length")!="true")
                throw new InvalidOperationException("Transport check failed: "+check);
        }
        if(File.ReadAllLines(Path.Combine(folder,pid+".events")).Count(line=>line=="fixture-info")!=1)
            throw new InvalidOperationException("Transport checks repeated a command.");
        Console.WriteLine("Server Commands checks passed for PID and STDIN.");
        var draftCheck=await core.ExecuteScriptAsync("""
            (()=>{
              const panel=document.createElement('section')
              const draft={tab:'Items',entries:[{id:'Base.Apple',label:'Apple',kind:'Item',source:'Food',
                command:'/additem "{player}" "Base.Apple" {quantity}'}],total:1,
                loaded:JSON.stringify(['TEST','pz','demo','Items',null,null,null,null,null,null])}
              const fixture={id:'pz',profile:'Local',prefix:'TEST',checked:true,online:false,setup:{revision:'demo'},
                tools:{'Item Spawner':draft}}
              document.body.append(panel)
              try{
                renderGameTool(panel,'Item Spawner',fixture,()=>{})
                const target=panel.querySelector('[aria-label="Manual player or ID"]')
                const item=panel.querySelector('.gt-choices button')
                item.click()
                if(!panel.querySelector('.gt-insert button').disabled)return 'missing target'
                target.value='Test Player'
                target.dispatchEvent(new Event('input'))
                item.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}))
                if(panel.querySelector('.gt-command-line').value!=='/additem "Test Player" "Base.Apple" 1')return 'draft'
                if(!panel.querySelector('.gt-command-send').disabled||!panel.querySelector('.gt-images'))return 'offline'
                return 'pass'
              }finally{panel.remove()}
            })()
            """);
        if(draftCheck!="\"pass\"")throw new InvalidOperationException("Spawner draft check failed: "+draftCheck);
        Console.WriteLine("Spawner passed: offline target guard, manual spaced name, Enter insertion, image controls.");
    }

    private async Task CheckCurseForgeSettings(DirectoryInfo fixture,CancellationToken token)
    {
        var core=view.CoreWebView2;
        if(!ServerChannel.CursePage("https://www.curseforge.com/hytale/server-mods/example") ||
           ServerChannel.CursePage("https://www.curseforge.com.invalid/hytale/mods/example") ||
           ServerChannel.CursePage("https://www.curseforge.com/hytale/mods/example?next=other"))
            throw new InvalidOperationException("Unexpected CurseForge page filter.");
        var path=Path.Combine(fixture.FullName,"Config","DesktopCurseForge.dat");
        await core.ExecuteScriptAsync("""
            window.cfProbe=document.createElement('section')
            document.body.append(cfProbe)
            eccCurseForgeKey(cfProbe)
            cfProbe.querySelector('details').open=true
            """);
        await WaitForPage("cfProbe.querySelector('output').textContent.startsWith('No override')",token);
        await core.ExecuteScriptAsync("""
            cfProbe.querySelector('input').value='ecc-cf-fixture-only'
            cfProbe.querySelector('button').click()
            """);
        await WaitForPage("cfProbe.querySelector('output').textContent.startsWith('Protected override')",token);
        if(!File.Exists(path)||System.Text.Encoding.UTF8.GetString(File.ReadAllBytes(path)).Contains("ecc-cf-fixture-only"))
            throw new InvalidOperationException("Unprotected credential or missing file.");
        await core.ExecuteScriptAsync("""
            cfProbe.replaceChildren()
            eccCurseForgeKey(cfProbe)
            cfProbe.querySelector('details').open=true
            """);
        await WaitForPage("cfProbe.querySelector('output').textContent.startsWith('Protected override')",token);
        if(await core.ExecuteScriptAsync("cfProbe.querySelector('input').value==='' && !cfProbe.textContent.includes('ecc-cf-fixture-only')")!="true")
            throw new InvalidOperationException("Credential unexpectedly returned to the page.");
        await core.ExecuteScriptAsync("cfProbe.querySelectorAll('button')[1].click()");
        await WaitForPage("cfProbe.querySelector('output').textContent.startsWith('No override')",token);
        if(File.Exists(path))throw new InvalidOperationException("Override was not cleared.");
        await core.ExecuteScriptAsync("cfProbe.remove();delete window.cfProbe");
        Console.WriteLine("CurseForge passed: protected key save, reopen, clear and page filtering. No network request.");
    }

    private async Task CheckServerControl(DirectoryInfo fixture, CancellationToken token)
    {
        // Development suite only. The portable release doesn't include test programs.
        var source=Path.Combine(root,"Tools","ServerControlFixture.cs");
        if(!File.Exists(source))return;
        var core=view.CoreWebView2;
        var folder=fixture.Parent!.CreateSubdirectory("Console Test").FullName;
        string exe=Path.Combine(folder,"EccFixture.exe");
        var compile=new System.Diagnostics.ProcessStartInfo(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows),"Microsoft.NET","Framework64","v4.0.30319","csc.exe"))
            {UseShellExecute=false,CreateNoWindow=true};
        foreach(var arg in new[]{"/nologo","/target:exe","/out:"+exe,source})compile.ArgumentList.Add(arg);
        using(var compiler=System.Diagnostics.Process.Start(compile)!)
        {
            await compiler.WaitForExitAsync(token);
            if(compiler.ExitCode!=0)throw new InvalidOperationException("Fixture compilation failed.");
        }
        var draft=new {id="custom",prefix="FIX",profile="Console Fixture",directory=folder,executable="EccFixture.exe",
            args="fixture-argument",launch="Manual",priority="Default",config="",protocol="Console",address="127.0.0.1",
            remote="",ram="",capacity=10,port=2456,save=5,restart=360,warning=5,poll=5,cpu=90,memory=90,retries=3,
            auto=false,boot=false,drain=false,monitor=false,readback=false,waiting=false};
        await core.ExecuteScriptAsync("""
            window.fixtureSaved=false
            chrome.webview.addEventListener('message',e=>{if(e.data.requestId===-1)window.fixtureSaved=e.data.ok?'ok':'error'})
            chrome.webview.postMessage({type:'profiles.create',requestId:-1,profile:
            """+JsonSerializer.Serialize(draft)+"})");
        await WaitForPage("!!window.fixtureSaved",token);
        var path=Path.Combine(fixture.FullName,"Profiles","Console_Fixture.json");
        var profile=System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(path))!;
        profile["HideConsoleWindow"]=true;
        profile["StopMethod"]="stdin";profile["SaveMethod"]="stdin";
        profile["StdinSaveCommand"]="save";profile["StdinStopCommand"]="stop";
        profile["ChatCommand"]="say {message}";
        profile["SaveWaitSeconds"]=1;profile["RestartDelaySeconds"]=1;
        File.WriteAllText(path,profile.ToJsonString());
        await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
        core.Reload();
        await WaitForPage("window.eccProfilesLoaded===true && profiles.some(p=>p.prefix==='FIX'&&p.checked)",token);
        await core.ExecuteScriptAsync("switchDesktop(profiles.find(p=>p.prefix==='FIX'));bringTool('Server Control')");
        try
        {
            await core.ExecuteScriptAsync("""
                window.refreshCheck=null
                eccRefreshCommands().then(()=>window.refreshCheck='ok',e=>window.refreshCheck=e.message)
                """);
            await WaitForPage("!!window.refreshCheck",token);
            if(await core.ExecuteScriptAsync("refreshCheck==='ok' && sim.prefix==='FIX'")!="true")
                throw new InvalidOperationException("Profile refresh failed: "+await core.ExecuteScriptAsync("refreshCheck"));
            int prior=0;
            foreach(string action in new[]{"start","restart","stop"})
            {
                if(action=="stop"){
                    await core.ExecuteScriptAsync("window.eccExit(false)");
                    await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=confirm]')",token);
                    if(await core.ExecuteScriptAsync("document.querySelector('.patch-decision').textContent.includes('[FIX]')")!="true")
                        throw new InvalidOperationException("Exit review did not list the managed server.");
                    await core.ExecuteScriptAsync("document.querySelector('.patch-decision button[value=cancel]').click()");
                    if(await core.ExecuteScriptAsync("sim.online&&!sim.pending")!="true")throw new InvalidOperationException("Exit cancel affected the test server.");
                    await core.ExecuteScriptAsync("window.eccExit(false)");
                    await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=confirm]')",token);
                    await core.ExecuteScriptAsync("document.querySelector('.patch-decision button[value=confirm]').click()");
                    // The test host refuses actual application exit after verified process shutdown.
                    await WaitForPage("!!document.querySelector('.patch-decision[open][role=alertdialog]')",token);
                    if(await core.ExecuteScriptAsync("document.querySelector('.patch-decision').textContent.includes('disabled in the test host')")!="true")
                        throw new InvalidOperationException("Unexpected shutdown response: "+await core.ExecuteScriptAsync("document.querySelector('.patch-decision p').textContent"));
                    await core.ExecuteScriptAsync("document.querySelector('.patch-decision button').click()");
                    if(servers!.Exiting)throw new InvalidOperationException("Failed exit did not release scheduler.");
                }else{
                    var approved=await core.ExecuteScriptAsync("(()=>{document.getElementById('"+action+"').click();if(!dialog.open||!dialog.querySelector('.patch-band'))return false;return true})()");
                    if(approved!="true")throw new InvalidOperationException("Missing Patch confirmation for "+action);
                    await WaitForPage("dialog.open && !!dialog.querySelector('#confirm:enabled')",token);
                    await core.ExecuteScriptAsync("dialog.querySelector('#confirm').click()");
                }
                await WaitForPage("!sim.pending && (sim.serverError || sim.pid!=="+prior+") ? true:false",token);
                if(action=="restart"){
                    // The monitor can observe the old PID exiting before Restart replies.
                    // Never retry a command. Independently check fresh managed ownership.
                    await core.ExecuteScriptAsync("""
                        window.restartedFix=null
                        serverRequest('status').then(reply=>{
                          const fix=reply.servers.find(row=>row.prefix==='FIX')
                          acceptServers(reply.servers)
                          window.restartedFix=fix?.online&&!fix.unknown&&!fix.shutdown&&!fix.launcherPending&&fix.gameIdentity&&
                            fix.gameIdentity===sim.gameIdentity&&fix.pid===sim.pid&&fix.started===sim.started?'verified':'unknown'
                        },()=>window.restartedFix='unavailable')
                        """);
                    await WaitForPage("!!window.restartedFix",token);
                    if(await core.ExecuteScriptAsync("restartedFix==='verified' && (!sim.serverError||sim.serverError.startsWith('Restart returned after the target changed.'))")!="true")
                        throw new InvalidOperationException("Restart ownership not confirmed.");
                    var boots=Directory.GetFiles(folder,"*.events");
                    if(boots.Length!=2||boots.Any(file=>File.ReadLines(file).FirstOrDefault()!="boot fixture-argument"))
                        throw new InvalidOperationException("Unexpected restart fixture count.");
                }
                int pid=int.Parse(await core.ExecuteScriptAsync("sim.pid"));
                if((action=="stop")!=(pid==0) || pid==prior || servers!.Busy!=(pid!=0) ||
                    await core.ExecuteScriptAsync(action=="restart"?"!eccErrors.length":"!sim.serverError && !eccErrors.length")!="true")
                    throw new InvalidOperationException(action+" failed: "+await core.ExecuteScriptAsync("[sim.serverError,eccErrors]"));
                prior=pid;
                if(action=="start"){
                    if(Environment.GetEnvironmentVariable("ECC_WALKTHROUGH")=="1"){
                        await core.ExecuteScriptAsync("window.debugPid=sim.pid;settingsNav.click()");
                        await WaitForPage("!!settingsPage.querySelector('.gs-save')",token);
                        await core.ExecuteScriptAsync("settingsPage.querySelector('[data-page=logging]').click();settingsPage.querySelector('[name=DebugMode]').click();settingsPage.querySelector('.gs-save').click()");
                        await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=save]')",token);
                        if(await core.ExecuteScriptAsync("document.querySelector('.patch-decision[open]').innerText.includes('[FIX]')")!="true")
                            throw new Exception("Debug review omitted the running fixture.");
                        await core.ExecuteScriptAsync("document.querySelector('.patch-decision button[value=cancel]').click()");
                        await WaitForPage("!document.querySelector('.patch-decision') && !settingsPage.querySelector('.gs-discard').disabled",token);
                        await core.ExecuteScriptAsync("settingsPage.querySelector('.gs-discard').click();switchDesktop(profiles.find(p=>p.prefix==='FIX'));bringTool('Server Control')");
                        if(await core.ExecuteScriptAsync("sim.online && sim.pid===debugPid")!="true")
                            throw new Exception("Debug cancellation changed the running fixture.");
                        Console.WriteLine("Debug review listed the running profile. Cancellation preserved the PID and left the draft available.");
                    }
                    await core.ExecuteScriptAsync("""
                        window.priorityCheck=null
                        ;(async()=>{
                          const p=sim
                          for(const priority of ['Below normal','Default']){
                            const gameIdentity=p.gameIdentity,pid=p.pid,started=p.started
                            p.setup=await updateStoredProfile(p,{priority})
                            if(!gameIdentity||p.pid!==pid||p.started!==started||p.gameIdentity!==gameIdentity)throw Error('Fixture identity changed')
                            const response=await serverRequest('priority',p,{gameIdentity,mode:priority.replace(' ',''),op:'Apply'})
                            if(!response.result.success||!response.result.applied)throw Error(priority+' · '+response.result.message)
                          }
                          window.priorityCheck='ok'
                        })().catch(e=>window.priorityCheck=e.message)
                        """);
                    await WaitForPage("!!window.priorityCheck",token);
                    if(await core.ExecuteScriptAsync("priorityCheck!=='ok'")=="true")
                        throw new InvalidOperationException("Priority fixture failed: "+await core.ExecuteScriptAsync("priorityCheck"));
                    Console.WriteLine("Profile refresh, Below normal apply and tracked Default restoration passed.");
                    await CheckLiveLogs(folder,pid,token);
                }
            }
            if(Directory.GetFiles(folder,"*.events").Length!=2)throw new InvalidOperationException("Missing fixture executions.");
            Console.WriteLine("Server Control passed: confirmations, launch, replacement PID, stop, close guard.");
            // Scheduled stops need a current monitored roster. Keep the direct controls on the original custom profile.
            var scheduled=System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(path))!;
            File.Copy(exe,Path.Combine(folder,"minecraft_server.exe"));
            var logFolder=Directory.CreateDirectory(Path.Combine(folder,"logs")).FullName;
            var latest=Path.Combine(logFolder,"latest.log");
            File.WriteAllText(latest,"Old session"+Environment.NewLine);
            File.WriteAllText(Path.Combine(folder,"maintenance.fixture"),"readiness");
            File.WriteAllText(Path.Combine(folder,"smoke-roster.fixture"),"synthetic");
            scheduled["Executable"]="minecraft_server.exe";
            scheduled["KnownGame"]="Minecraft";
            scheduled["StdinPreferWindow"]=false;
            scheduled["StdinSaveCommand"]="save-all";
            scheduled["SaveWaitSeconds"]=1; // Exercise status polling during the save wait.
            scheduled["ServerLogRoot"]=logFolder;
            scheduled["ServerLogFile"]="latest.log";
            scheduled["ServerLogPath"]=latest;
            File.WriteAllText(path,scheduled.ToJsonString());
            await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
            core.Reload();
            await WaitForPage("window.eccProfilesLoaded===true && profiles.some(p=>p.prefix==='FIX'&&p.checked)",token);
            await core.ExecuteScriptAsync("opsNav.click()");
            await WaitForPage("document.querySelector('.eo-create')?.disabled===false",token);
            var saved=await core.ExecuteScriptAsync("""
                (()=>{
                    opsPage.querySelector('.eo-create').click()
                    const form=opsPage.querySelector('.eo-editor .eo-form')
                    form.elements.prefix.value='FIX'
                    form.elements.kind.value='Start'
                    const at=new Date(Date.now()+6500)
                    form.elements.due.value=new Date(at-at.getTimezoneOffset()*60000).toISOString().slice(0,19)
                    form.requestSubmit()
                    const confirm=opsPage.querySelector('.eo-review [type=submit]')
                    if(!confirm)return false
                    confirm.click()
                    return true
                })()
                """);
            if(saved!="true")throw new InvalidOperationException("Operations editor review failed.");
            await WaitForPage("!!opsPage.querySelector('.eo-row') && !opsPage.querySelector('dialog[open]')",token);
            await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
            core.Reload();
            await WaitForPage("window.eccProfilesLoaded===true && profiles.some(p=>p.prefix==='FIX'&&p.online)",token);
            await VerifySmokeRoster(folder,token);
            await core.ExecuteScriptAsync("""
                window.operationRequest('Save',{prefix:'FIX',kind:'Stop',minutes:0,enabled:true,due:Date.now()+5000,repeat:'Once',
                    profileRevision:profiles.find(p=>p.prefix==='FIX').setup.revision}).then(()=>{window.smokeStop='saved';opsNav.click()},e=>window.smokeStop=e.message)
                """);
            await WaitForPage("!!window.smokeStop",token);
            if(await core.ExecuteScriptAsync("window.smokeStop==='saved'")!="true")throw new InvalidOperationException("Smoke stop schedule rejected: "+await core.ExecuteScriptAsync("window.smokeStop"));
            await WaitForPage("profiles.some(p=>p.prefix==='FIX'&&p.checked&&!p.online) && !!opsPage.querySelector('.eo-tabs')",token);
            await core.ExecuteScriptAsync("[...opsPage.querySelectorAll('.eo-tabs button')].find(b=>b.textContent==='History').click();window.eccOperations.refresh()");
            await WaitForPage("opsPage.querySelectorAll('.eo-row').length>=5",token);
            if(Directory.GetFiles(folder,"*.events").Length!=3 ||
                await core.ExecuteScriptAsync("!eccErrors.length && opsPage.innerText.includes('Succeeded')")!="true")
                throw new InvalidOperationException("Scheduled process or history mismatch: "+await core.ExecuteScriptAsync("eccErrors"));
            Console.WriteLine("Operations passed: reviewed schedule, WebView reload, automatic start and stop, manual and scheduled history.");
            await CheckDiscord(fixture,folder,token);
            File.Delete(Path.Combine(folder,"maintenance.fixture"));
            File.Delete(Path.Combine(folder,"smoke-roster.fixture"));
            // Exercise the native monitor independent of WebView status polling.
            profile["EnableAutoRestart"]=true;
            profile["MaxRestartsPerHour"]=1;
            profile["EccDesktop"]!["auto"]=true;
            File.WriteAllText(path,profile.ToJsonString());
            await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
            core.Reload();
            await WaitForPage("window.eccProfilesLoaded===true && profiles.some(p=>p.prefix==='FIX'&&p.checked)",token);
            int before=Directory.GetFiles(folder,"*.events").Length;
            await core.ExecuteScriptAsync("window.testServer=profiles.find(p=>p.prefix==='FIX');void serverRequest('start',testServer).then(r=>acceptServers(r.servers))");
            await WaitForPage("testServer.online",token);
            var firstPid=await core.ExecuteScriptAsync("testServer.pid");
            File.WriteAllText(Path.Combine(folder,"exit-"+firstPid+".fixture"),"");
            await WaitForPage("testServer.online&&testServer.pid!=="+firstPid,token);
            await core.ExecuteScriptAsync("void serverRequest('stop',testServer,{gameIdentity:testServer.gameIdentity}).then(r=>acceptServers(r.servers))");
            await WaitForPage("!testServer.online",token);
            await Task.Delay(4500,token);
            if(Directory.GetFiles(folder,"*.events").Length!=before+2 ||
                await core.ExecuteScriptAsync("!testServer.recoveryDue&&!testServer.online&&!eccErrors.length")!="true")
                throw new InvalidOperationException("Unexpected recovery count.");
            Console.WriteLine("Monitor passed: verified fixture exit, one replacement PID and deliberate stop.");
            // A second synthetic exit gives a real pending deadline. Reject an
            // obsolete deadline first, then exercise the visible cancel action.
            profile["MaxRestartsPerHour"]=2;
            profile["RestartDelaySeconds"]=8;
            File.WriteAllText(path,profile.ToJsonString());
            await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
            core.Reload();
            await WaitForPage("window.eccProfilesLoaded===true && profiles.some(p=>p.prefix==='FIX'&&p.checked)",token);
            int beforeCancel=Directory.GetFiles(folder,"*.events").Length;
            await core.ExecuteScriptAsync("""
                window.testServer=profiles.find(p=>p.prefix==='FIX')
                switchDesktop(testServer);bringTool('Server Control')
                void serverRequest('start',testServer).then(r=>acceptServers(r.servers))
                """);
            await WaitForPage("testServer.online&&testServer.pid>0",token);
            var cancelPid=await core.ExecuteScriptAsync("testServer.pid");
            File.WriteAllText(Path.Combine(folder,"exit-"+cancelPid+".fixture"),"");
            await WaitForPage("!testServer.online&&!!testServer.recoveryDue&&!document.querySelector('#stop').disabled",token);
            await core.ExecuteScriptAsync("""
                window.cancelDeadline=testServer.recoveryDue
                void serverRequest('cancelrecovery',{...testServer,recoveryDue:cancelDeadline-1}).then(
                  ()=>window.staleCancel='accepted',()=>window.staleCancel='refused')
                """);
            await WaitForPage("!!window.staleCancel",token);
            if(await core.ExecuteScriptAsync("staleCancel==='refused'&&testServer.recoveryDue===cancelDeadline&&!testServer.online")!="true")
                throw new InvalidOperationException("Stale cancellation changed active recovery.");
            await core.ExecuteScriptAsync("document.querySelector('#stop').click()");
            await WaitForPage("!testServer.recoveryDue",token);
            // Cross the original deadline and one full monitor polling interval.
            await WaitForPage("Date.now()>cancelDeadline+4000",token);
            if(Directory.GetFiles(folder,"*.events").Length!=beforeCancel+1 ||
                await core.ExecuteScriptAsync("!testServer.recoveryDue&&!testServer.online&&!eccErrors.length")!="true")
                throw new InvalidOperationException("Cancelled recovery launched another fixture.");
            Console.WriteLine("Cancellation passed: stale deadline refused, retry cancelled and no replacement after the deadline.");
        }
        finally
        {
            File.WriteAllText(Path.Combine(folder,"exit.fixture"),"");
            await Task.Delay(350);
        }
    }

    private async Task CheckMaintenance(DirectoryInfo fixture,CancellationToken token)
    {
        var core=view.CoreWebView2;
        var dir=fixture.Parent!.CreateSubdirectory("Maintenance").FullName;
        string config=Path.Combine(dir,"server.properties");
        File.WriteAllText(config,"enable-rcon=false\r\nrcon.port=25575\r\nrcon.password=\r\n");
        File.WriteAllText(Path.Combine(dir,"server.jar"),"fixture");
        File.WriteAllText(Path.Combine(dir,"start.bat"),"java -jar server.jar %*\r\n");
        var start=await core.ExecuteScriptAsync("""
            (directory=>{
              home.click()
              const w=document.querySelector('#profileWizard'),next=()=>w.querySelector('[type=submit]').click()
              const set=(k,v)=>{const el=w.querySelector('[name='+k+']');el.value=v
                el.dispatchEvent(new Event('input'));el.dispatchEvent(new Event('change'))}
              window.openProfileWizard(true);next()
              set('prefix','MAINT');set('profile','Maintenance');set('directory',directory);set('port',25579);next()
              return true
            })
            """+"("+JsonSerializer.Serialize(dir)+")");
        if(start!="true")throw new Exception("Maintenance server details unavailable.");
        await WaitForPage("!profileWizard.hasAttribute('aria-busy') && !!profileWizard.querySelector('[name=launch]')",token);
        await core.ExecuteScriptAsync("""
            (()=>{
              const w=document.querySelector('#profileWizard')
              for(const [k,v] of [['launch','Managed copy'],['executable','start.bat'],['args','nogui']]){
                const el=w.querySelector('[name='+k+']');el.value=v
                el.dispatchEvent(new Event('input'));el.dispatchEvent(new Event('change'))
              }
              w.querySelector('[type=submit]').click()
            })()
            """);
        await WaitForPage("!profileWizard.hasAttribute('aria-busy') && !!profileWizard.querySelector('[name=protocol]')",token);
        start=await core.ExecuteScriptAsync("""
            (()=>{
              const w=document.querySelector('#profileWizard'),next=()=>w.querySelector('[type=submit]').click()
              const set=(k,v)=>{const el=w.querySelector('[name='+k+']');el.value=v
                el.dispatchEvent(new Event('input'));el.dispatchEvent(new Event('change'))}
              set('protocol','RCON');set('remote',25575);set('credentialMode','apply');set('serverCredential','ECC-SYNTHETIC-A')
              next();next();next()
              return true
            })()
            """);
        if(start!="true")throw new Exception("Maintenance wizard controls unavailable.");
        await WaitForPage("!profileWizard.open||!!profileWizard.querySelector('[data-credential-recovery]')||(!profileWizard.querySelector('[type=submit]').disabled&&profileWizard.querySelector('output').textContent.length>0)",token);
        if(!File.ReadAllText(config).Contains("ECC-SYNTHETIC-A"))throw new Exception("Wizard credential write failed.");
        await core.ExecuteScriptAsync("""
            if(profileWizard.open)Array.from(profileWizard.querySelectorAll('button')).find(b=>b.textContent==='Done').click()
            window.mProfile=profiles.find(p=>p.prefix==='MAINT')
            switchDesktop(mProfile);bringTool('Server Manager')
            window.mPanel=()=>document.querySelector('[data-name="Server Manager"] .eccEditor')
            window.mClick=k=>{const b=mPanel().querySelector('[data-action="'+k+'"]');if(!b||b.disabled||!b.offsetWidth)throw Error(k);b.click()}
            window.mFrames=[]
            requestAnimationFrame(function sample(t){if(window.mFrames){mFrames.push(t);requestAnimationFrame(sample)}})
            """);
        foreach(var op in new[]{"launcher:apply","launcher:inspect","launcher:restore","credentials:apply","credentials:inspect","credentials:rescan"}){
            if(op=="credentials:apply")await core.ExecuteScriptAsync("mClick('page:Credentials');mPanel().querySelector('[data-secret]').value='ECC-SYNTHETIC-B'");
            if(await core.ExecuteScriptAsync($"mClick('{op}');mProfile.editor.saving")!="true")throw new Exception("Maintenance submit failed "+op);
            if(op=="credentials:apply"){
                await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=apply]') || !mProfile.editor.saving",token);
                if(await core.ExecuteScriptAsync("""
                  (()=>{
                    const d=document.querySelector('.patch-decision[open]')
                    if(!d||!d.innerText.includes('rcon.password')||d.innerText.includes('ECC-SYNTHETIC'))return false
                    d.querySelector('button[value=apply]').click()
                    return true
                  })()
                  """)!="true")throw new Exception("Credential preview was missing or not redacted.");
            }
            await WaitForPage("!mProfile.editor.saving",token);
            var message=await core.ExecuteScriptAsync("mPanel().querySelector('output').textContent");
            if(message.Contains("ECC-SYNTHETIC")||message.Contains("failed")||message.Contains("Stop this server"))throw new Exception("Maintenance operation rejected "+op);
            if(op=="launcher:apply"&&(Directory.GetFiles(dir,".ecc-managed-*.bat").Length!=0||
                Directory.GetFiles(Path.Combine(fixture.FullName,"Requirements","GameWork","Launchers"),".ecc-managed-*.bat").Length!=1))
                throw new Exception("Expected one managed BAT under ECC only.");
        }
        if(!File.ReadAllText(config).Contains("ECC-SYNTHETIC-B")||await core.ExecuteScriptAsync("mProfile.setup.launch==='Original'&&!JSON.stringify(mProfile.setup).includes('ECC-SYNTHETIC')&&!eccErrors.length")!="true")
            throw new Exception("Maintenance readback failed.");
        Console.WriteLine("Maintenance wizard and manager passed. Frame intervals in ms "+await core.ExecuteScriptAsync("""
            (()=>{const a=mFrames;mFrames=null;const d=a.slice(1).map((v,i)=>v-a[i]).sort((x,y)=>x-y)
            return {frames:d.length,p95:d[Math.floor(d.length*.95)],max:d.at(-1),overBudget:d.filter(x=>x>16.7).length,over20:d.filter(x=>x>20).length}})()
            """));
    }

    private static DirectoryInfo CreateSmokeFixture(string root)
    {
        var path=Path.Combine(root,"Desktop","Host","obj","smoke-"+Guid.NewGuid().ToString("N"));
        // The selected screenshot can be in Docs. Verify the separate scratch tree too.
        StorageInventory.CheckOwnership(root,path);
        if(Directory.Exists(path)||File.Exists(path))throw new IOException("Smoke fixture already exists.");
        return Directory.CreateDirectory(path);
    }

    private static void RemoveSmokeFixture(string root,DirectoryInfo fixture)
    {
        StorageInventory.CheckOwnership(root,fixture.FullName);
        for(int attempt=0;;attempt++){
            try{fixture.Delete(true);return;}
            catch(Exception ex) when(attempt<24 && (ex is IOException or UnauthorizedAccessException)){Thread.Sleep(150);}
        }
    }

    private async Task CheckProfileStorage(string captureDirectory, CancellationToken token)
    {
        var core = view.CoreWebView2;
        async Task CaptureFixture(string name)
        {
            if (Environment.GetEnvironmentVariable("ECC_WALKTHROUGH") != "1") return;
            await Task.Delay(220,token);
            await using var image=StorageInventory.OpenCapture(root,Path.Combine(captureDirectory,name+".png"));
            await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png,image).WaitAsync(token);
        }
        using var smokeLifetime=CancellationTokenSource.CreateLinkedTokenSource(token);
        token=smokeLifetime.Token;
        var scratch=CreateSmokeFixture(root);
        try
        {
            var fixture=scratch.CreateSubdirectory("ECC");
            // A worker may only handle its own portable installation. Use the embedded
            // inventory to isolate code from user profiles, secrets, logs and games.
            var workers = StorageInventory.ReadManaged().Where(file =>
                file.StartsWith("Modules/",StringComparison.Ordinal) ||
                     file.StartsWith("Desktop/",StringComparison.Ordinal) && file.EndsWith(".ps1",StringComparison.Ordinal) ||
                     file=="Desktop/Host/bin/Portable/Ecc.ProfileTypes.dll");
            foreach(var file in workers.Append("Config/DefaultProfileTemplates.json").Append("Config/LaunchArgCatalog.json")){
                // PrepareDiscordFixture supplies only a synthetic transport when available.
                if(file is "Desktop/DiscordBridge.ps1" or "Modules/DiscordListener.psm1")continue;
                var source=Path.Combine(root,file);
                var destination=Path.Combine(fixture.FullName,file);
                DiagnosticExports.Check(source);
                Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                DiagnosticExports.Check(destination);
                File.Copy(source,destination);
                using var originalCode=File.OpenRead(source);
                using var stagedCode=File.OpenRead(destination);
                if(!System.Security.Cryptography.SHA256.HashData(originalCode).SequenceEqual(System.Security.Cryptography.SHA256.HashData(stagedCode)))
                    throw new IOException("Smoke worker copy changed.");
            }
            string game = scratch.CreateSubdirectory("Test Game").FullName;
            var malformed=Path.Combine(fixture.CreateSubdirectory("Profiles").FullName,"malformed.json");
            await File.WriteAllTextAsync(malformed,"{",token);
            try{
                StorageInventory.CheckOwnership(fixture.FullName);
                throw new InvalidOperationException("Malformed profile did not block storage.");
            }catch(JsonException){}
            finally{File.Delete(malformed);}
            Console.WriteLine("Malformed profile blocked storage before recording.");
            using(var interrupted=new DesktopSession(fixture.FullName)){
                if(interrupted.Interrupted)throw new InvalidOperationException("Unexpected session state.");
                try{
                    using var duplicate=new DesktopSession(fixture.FullName);
                    throw new InvalidOperationException("Concurrent host was not refused.");
                }catch(IOException){}
            }
            using(var resumed=new DesktopSession(fixture.FullName)){
                if(!resumed.Interrupted)throw new InvalidOperationException("Interrupted session was not detected.");
                resumed.Complete();
            }
            using(var clean=new DesktopSession(fixture.FullName)){
                if(clean.Interrupted)throw new InvalidOperationException("Clean shutdown did not clear session state.");
                clean.Complete();
            }
            File.WriteAllText(Path.Combine(game,"server.jar"),"fixture");
            const string original="# Minecraft server properties\r\n# Café · Survival\r\nserver-port=25565\r\nmax-players=37\r\ngamemode=survival\r\ndifficulty=normal\r\nspawn-protection=16\r\nview-distance=10\r\nsimulation-distance=8\r\nwhite-list=true\r\nonline-mode=true\r\npvp=false\r\nenable-rcon=false\r\n";
            File.WriteAllText(Path.Combine(game,"server.properties"),original,new System.Text.UTF8Encoding(true));
            File.WriteAllText(Path.Combine(game,"whitelist.json"),"[]");
            core.Settings.IsWebMessageEnabled = true;
            PrepareDiscordFixture(fixture);
            servers=new ServerChannel(fixture.FullName,fixture.FullName,token,new DiscordAiFixture());
            AttachLifetime(core,new Uri(core.Source),servers,token);
            servers.PausedForRecovery=true;
            AttachSettings(core,new Uri(core.Source),fixture.FullName,token);
            AttachAgents(core,new Uri(core.Source),fixture.FullName,token,true);
            servers.Attach(core,new Uri(core.Source));
            await new ProfileChannel(root,fixture.FullName,token,servers).Attach(core,new Uri(core.Source));
            telemetry=new PerformanceFeed(root,core,new Uri(core.Source),fixture.FullName);
            servers.History=telemetry.History;
            for(int pass=0;pass<2;pass++)
            {
                var broken=Path.Combine(fixture.FullName,"Profiles","ECC-broken-test.json");
                if(pass==1)await File.WriteAllTextAsync(broken,JsonSerializer.Serialize(new{FolderPath=game,Prefix="!invalid!",GameName="invalid-profile-private-marker"}),token);
                await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
                core.Reload();
                await WaitForPage("typeof window.eccProfilesLoaded==='boolean'",token);
                if (await core.ExecuteScriptAsync("window.eccProfilesLoaded && eccErrors.length===0 && profiles.length==="+pass) != "true")
                    throw new InvalidOperationException("Profile load failed: "+await core.ExecuteScriptAsync("[eccErrors,document.body.innerText.slice(-500)]"));
                if(pass==1){
                    if(!ProfileChannel.IsProfileFolder(fixture.FullName)||ProfileChannel.IsProfileFolder("relative-folder"))
                        throw new InvalidOperationException("Folder validation failed.");
                    if(await core.ExecuteScriptAsync("""
                        (()=>{
                          const status=document.querySelector('#profileStatus'), popup=document.querySelector('#profilesLibrary')
                          if(status.hidden||!document.querySelector('#addProfile').disabled)return false
                          status.querySelector('button').click()
                          return !popup.hidden && popup.querySelector('.profile-warning')?.textContent.includes('ECC-broken-test.json')
                            && !popup.textContent.includes('invalid-profile-private-marker') && !!popup.querySelector('.pl-row')
                        })()
                        """)!="true")throw new InvalidOperationException("Profile isolation UI failed.");
                    await CaptureFixture("ProfileRecovery");
                    File.Delete(broken);
                    await core.ExecuteScriptAsync("document.querySelector('#profilesLibrary .recheck').click()");
                    await WaitForPage("!document.querySelector('#profilesLibrary .profile-warning') && !document.querySelector('#addProfile').disabled && profiles.length===1",token);
                    if(Environment.GetEnvironmentVariable("ECC_WALKTHROUGH")=="1"){
                        await core.ExecuteScriptAsync("const libraryFilter=document.querySelector('#profilesLibrary input[type=search]');libraryFilter.value='missing-fixture';libraryFilter.dispatchEvent(new Event('input'))");
                        await WaitForPage("document.querySelector('#profilesLibrary .pl-row').offsetWidth===0",token);
                        await core.ExecuteScriptAsync("document.querySelector('#profilesLibrary input[type=search]').value='MC3';document.querySelector('#profilesLibrary input[type=search]').dispatchEvent(new Event('input'))");
                        await WaitForPage("document.querySelector('#profilesLibrary .pl-row').offsetWidth>0",token);
                        await core.ExecuteScriptAsync("Array.from(document.querySelectorAll('#profilesLibrary button')).find(b=>b.textContent==='Verify all').click()");
                        await WaitForPage("document.querySelector('#profilesLibrary').textContent.includes('1 reviewed')",token);
                        await CaptureFixture("VerifyAll");
                    }
                    await core.ExecuteScriptAsync("home.click()");
                    Console.WriteLine("Profile isolation and recheck passed.");
                    break;
                }
                await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=resume]')",token);
                await CaptureFixture("Resume");
                await core.ExecuteScriptAsync("document.querySelector('.patch-decision button[value=resume]').click()");
                await WaitForPage("document.getElementById('session-recovery').hidden",token);
                if(servers.PausedForRecovery)throw new InvalidOperationException("Recovery was not acknowledged.");
                Console.WriteLine("Session recovery passed: exclusive owner, interrupted launch, paused queue and resume.");
                var start = await core.ExecuteScriptAsync("""
                    (directory=>{
                      const w=document.querySelector('#profileWizard'),next=()=>w.querySelector('[type=submit]').click()
                      const input=(key,v)=>{const el=w.querySelector('[name='+key+']');el.value=v;el.dispatchEvent(new Event('input'))}
                      window.openProfileWizard(true)
                      for(const name of ['Terraria','Rust','ARK','Minecraft']){
                        const button=[...w.querySelectorAll('.wGames button')].find(b=>b.textContent.trim()===name)
                        if(!button)throw Error('Missing wizard choice '+name)
                        button.click()
                        if(w.querySelector('.wGames [aria-pressed=true]')?.textContent.trim()!==name)
                          throw Error('Could not select '+name)
                      }
                      next()
                      input('prefix','MC3');input('profile','Café Test');input('directory',directory);input('capacity',37)
                      next()
                      return true
                    })
                    """ + "(" + JsonSerializer.Serialize(game) + ")");
                if(start!="true")throw new InvalidOperationException("Wizard interaction failed: "+await core.ExecuteScriptAsync("eccErrors"));
                await WaitForPage("!profileWizard.hasAttribute('aria-busy') && !!profileWizard.querySelector('[name=launch]')",token);
                await core.ExecuteScriptAsync("for(let i=0;i<4;i++)profileWizard.querySelector('[type=submit]').click()");
                await WaitForPage("!document.querySelector('#profileWizard').open || document.querySelector('#profileWizard output').textContent.length>0 && !document.querySelector('#profileWizard [type=submit]').disabled", token);
                if(await core.ExecuteScriptAsync("profiles.length===1")!="true")
                    throw new InvalidOperationException("Save failed: "+await core.ExecuteScriptAsync("[eccErrors,document.querySelector('#profileWizard output').textContent]"));
                await core.ExecuteScriptAsync("settingsNav.click()");
                await WaitForPage("!!settingsPage.querySelector('.gs-save') || settingsPage.querySelector('.gs-state')?.textContent==='Unavailable'",token);
                if(await core.ExecuteScriptAsync("""
                    (()=>{
                      const menu=settingsPage.querySelectorAll('[data-page]');
                      const sections='general appearance downloads disabledMods curseforge images servers automation browser performance logging updates about'.split(' ');
                      if(menu.length!==sections.length||sections.some(page=>![...menu].some(button=>button.dataset.page===page)))return false;
                      for(const b of menu)b.click();
                      settingsPage.querySelector('[data-page=images]').click();
                      if(!settingsPage.querySelector('[aria-label="Image source folder"]'))return false;
                      settingsPage.querySelector('[data-page=logging]').click();
                      settingsPage.querySelector('[name=DesktopMultiDayBudget]').click();
                      settingsPage.querySelector('[name=DesktopRecording]').click();
                      settingsPage.querySelector('[data-page=appearance]').click();
                      settingsPage.querySelector('[name=DesktopReduceMotion]').click();
                      settingsPage.querySelector('.gs-save').click();
                      return !eccErrors.length;
                    })()
                    """)!="true")throw new InvalidOperationException("Settings UI failed "+await core.ExecuteScriptAsync("eccErrors"));
                await WaitForPage("settingsPage.querySelector('.gs-bottom .gs-status').textContent.includes('Settings saved and checked.')",token);
                if(await core.ExecuteScriptAsync("document.documentElement.classList.contains('reduce-motion')")!="true" || pendingSettings)
                    throw new InvalidOperationException("Global settings save failed "+await core.ExecuteScriptAsync("settingsPage.querySelector('.gs-status').textContent"));
                await core.ExecuteScriptAsync("""
                    const testSize=settingsPage.querySelector('[aria-label="Icon size"]');
                    testSize.value='small'; testSize.onchange();
                    settingsPage.querySelector('.personal-head button').click();
                    control.style.left='120px';control.style.right='auto';
                    eccWindowLayout.commit([control]);
                    void eccLayout.save().then(()=>window.layoutDone=true)
                    """);
                await WaitForPage("!!window.layoutDone",token);
            }
            if(Directory.GetFiles(Path.Combine(fixture.FullName,"Profiles"),"*.json").Length!=1 ||
                await core.ExecuteScriptAsync("profiles[0].prefix==='MC3' && profiles[0].profile==='Café Test' && profiles[0].capacity==37 && !profiles[0].online && document.querySelector('#fleet').rows.length===1")!="true")
                throw new InvalidOperationException("Profile reload mismatch.");
            Console.WriteLine("Profile persistence passed: clean library, wizard, disk commit, fresh page load.");
            await core.ExecuteScriptAsync("void eccSettingsReady.then(async()=>window.settingsCheck=await eccVerifyFiles())");
            await WaitForPage("!!window.settingsCheck",token);
            if(await core.ExecuteScriptAsync("window.settingsCheck.startsWith('All ') && eccPreferences.DesktopReduceMotion && document.documentElement.classList.contains('reduce-motion')")!="true")
                throw new InvalidOperationException("Settings reload or runtime file check failed.");
            var captures=Path.Combine(fixture.FullName,"Logs","Desktop","Recordings");
            var segment=Directory.GetFiles(captures,"*.jsonl").Single();
            using(var sampleFile=new StreamReader(new FileStream(segment,FileMode.Open,FileAccess.Read,FileShare.ReadWrite)))
            using(var sample=JsonDocument.Parse(sampleFile.ReadLine()!)){
                if(!sample.RootElement.TryGetProperty("utc",out _)||!sample.RootElement.TryGetProperty("ram",out _)||
                   sample.RootElement.EnumerateObject().Any(v=>v.Name=="utc" ? !v.Value.TryGetDateTime(out var stamp)||stamp.Kind!=DateTimeKind.Utc :
                       v.Name=="journal.events" ? v.Value.ValueKind!=JsonValueKind.Array : v.Value.ValueKind!=JsonValueKind.Number))
                    throw new InvalidOperationException("Unexpected recorder payload.");
            }
            Console.WriteLine("Global Settings passed: thirteen pages including browser access, image repair, save, reload, reduced motion, numeric recording and required file check.");
            await CaptureFixture("GlobalSettings");
            if(await core.ExecuteScriptAsync("switchDesktop(profiles[0]); eccLayout.get().icons?.size==='small' && control.style.left==='120px' && !eccErrors.length")!="true")
                throw new InvalidOperationException("Desktop layout did not survive reload.");
            await core.ExecuteScriptAsync("void eccLayout.reset(); home.click()");
            await core.ExecuteScriptAsync("settingsNav.click()");
            await WaitForPage("!!settingsPage.querySelector('[data-page=logging]')",token);
            await core.ExecuteScriptAsync("settingsPage.querySelector('[data-page=logging]').click()");
            await WaitForPage("document.querySelector('#journal-health')?.textContent.includes('Healthy') && document.querySelector('#recording-health .gs-rec-state')?.textContent==='Recording'",token);
            if(await core.ExecuteScriptAsync("recStatus.textContent.includes('Active') && listenerStatus.textContent.includes(location.host) && !recStatus.closest('button')")!="true")
                throw new Exception("Recording and listener footer did not match the native session.");
            await CaptureFixture("RecordingFooter");
            if(await core.ExecuteScriptAsync("settingsPage.querySelector('[name=DesktopMultiDayBudget]').checked && ['Replay','Private','Sanitized','HistoryPreview','Preview','RetryRecording'].every(key=>settingsPage.querySelector('[data-diag='+key+']'))")!="true")
                throw new Exception("Diagnostics controls or budget persistence failed.");
            await core.ExecuteScriptAsync("settingsPage.querySelector('[name=DesktopRecording]').click();settingsPage.querySelector('.gs-save').click()");
            await WaitForPage("document.querySelector('#recording-health')?.textContent.startsWith('Off')",token);
            if(await core.ExecuteScriptAsync("document.querySelector('#recStatus').textContent.includes('Off')")!="true")
                throw new Exception("Recording footer remained active after settings changed.");
            foreach(var op in new[]{"Sanitized","Private"}){
                await core.ExecuteScriptAsync($"settingsPage.querySelector('[data-diag={op}]').click()");
                await WaitForPage("!!document.querySelector('.patch-decision[open] button[value=yes]')",token);
                await CaptureFixture(op);
                await core.ExecuteScriptAsync("document.querySelector('.patch-decision[open] button[value=yes]').click()");
                await WaitForPage("!settingsPage.querySelector('[data-diag=Private]').disabled",token);
                var ext=op=="Private"?"*.zip":"*.json";
                if(Directory.GetFiles(Path.Combine(fixture.FullName,"Exports"),ext).Length!=1||!File.Exists(segment))
                    throw new Exception("Desktop recording export test failed: "+op);
            }
            await core.ExecuteScriptAsync("settingsPage.querySelector('[data-diag=HistoryPreview]').click()");
            await WaitForPage("!!document.querySelector('.patch-decision[open] textarea')||!settingsPage.querySelector('[data-diag=HistoryPreview]').disabled",token);
            if(await core.ExecuteScriptAsync("document.querySelector('.patch-decision[open] textarea')?.value.includes("+JsonSerializer.Serialize(Path.GetFileName(segment))+")")!="true")
                throw new Exception("History review did not show the recording.");
            await CaptureFixture("History");
            await core.ExecuteScriptAsync("document.querySelector('.patch-decision[open] button[value=move]').click()");
            await WaitForPage("!settingsPage.querySelector('[data-diag=HistoryPreview]').disabled",token);
            if(File.Exists(segment)||Directory.GetFiles(Path.Combine(fixture.FullName,"Exports"),"Private-History-*.zip").Length!=1)
                throw new Exception("Reviewed history archive failed.");
            Console.WriteLine("History passed: reviewed exact files and confirmed archival of disposable recording.");
            await core.ExecuteScriptAsync("home.click()");
            Console.WriteLine("Diagnostics passed: journal health, recording, budget, private ZIP, sanitized report and original retention.");
            Console.WriteLine("Personalization passed: profile icon size and window placement survived WebView reload.");
            await core.ExecuteScriptAsync("perfNav.click()");
            await WaitForPage("series[0].length>=2 && series[1].length>=2 && perfPage.querySelectorAll('.pf-track canvas:first-child').length===5 && [...perfPage.querySelectorAll('.pf-track canvas:first-child')].every(c=>c.width>100 && c.height>40 && c.width!==300 && c.clientHeight>40) || eccErrors.length>0",token);
            await CaptureFixture("Performance");
            if(await core.ExecuteScriptAsync("""
                (()=>{
                  if(eccErrors.length||desk.hidden===false||!dashboard.hidden||!series[0].length||
                     !series[1].length||!document.querySelector('#disk-menu button:nth-child(2)'))return false
                  document.querySelector('#disk-picker').click()
                  document.querySelector('#disk-menu button:nth-child(2)').click()
                  perfPage.querySelectorAll('.pf-card')[4].click()
                  return !!perfPage.querySelector('.pf-detail[open]')
                })()
                """)!="true")throw new InvalidOperationException("Host graph did not expand");
            await WaitForPage("perfPage.querySelectorAll('.pf-stats').length===2 && perfPage.querySelector('.pf-stats').textContent.includes('Samples') && perfPage.querySelector('.pf-detail canvas').width>300",token);
            if(await core.ExecuteScriptAsync("""
                (()=>{
                  perfPage.querySelector('.pf-detail button').click()
                  perfPage.querySelector('.pf-range button:last-child').click()
                  Array.from(perfPage.querySelectorAll('.pf-switch button')).find(b=>b.textContent==='AI Metrics').click()
                  return perfPage.querySelectorAll('.pf-track canvas:first-child').length===3
                })()
                """)!="true")throw new InvalidOperationException("Performance failed: "+await core.ExecuteScriptAsync("[eccErrors,perfPage.innerText.slice(0,300)]"));
            await WaitForPage("perfPage.querySelector('.pf-strip')?.textContent.includes('Ollama') && perfPage.querySelector('canvas')?.width>100",token);
            await core.ExecuteScriptAsync("switchDesktop(profiles[0]);openTool('Performance')");
            await WaitForPage("!desk.hidden && perfPage.hidden && sim.prefix==='MC3' && document.querySelectorAll('.serverMetrics .pf-track canvas:first-child').length===6 && document.querySelector('.serverMetrics .pf-bar button:last-child')?.textContent==='1 hour'",token);
            await core.ExecuteScriptAsync("showPerformance(profiles[0].prefix)");
            await WaitForPage("perfPage.querySelector('select')?.value==='MC3'",token);
            foreach(var key in new[]{"Enter"," "})
            {
                await core.ExecuteScriptAsync("perfPage.querySelector('.pf-card').dispatchEvent(new KeyboardEvent('keydown',{key:'"+key+"'}))");
                await WaitForPage("perfPage.querySelector('.pf-detail[open] .pf-stats')?.textContent.includes('Samples')",token);
                await core.ExecuteScriptAsync("perfPage.querySelector('.pf-detail').dispatchEvent(new Event('cancel'))");
                await WaitForPage("!document.querySelector('.pf-detail')",token);
            }
            Console.WriteLine("Graph detail passed: host dual series and repeated keyboard open and close for MC3.");
            await core.ExecuteScriptAsync("home.click()");
            Console.WriteLine("Performance passed: native CPU and RAM samples, disk selection, five host and six server graphs, AI Metrics and server routing.");
            await core.ExecuteScriptAsync("agentNav.click()");
            await WaitForPage("!!document.querySelector('.ea-config:not(:disabled)')",token);
            await core.ExecuteScriptAsync("""
                void (async()=>{
                  try {
                    let blocked=false;
                    try{await agentRequest('Save',{provider:'local',endpoint:'https://example.com'})}
                    catch(e){blocked=e.message.includes('private IPv4')}
                    if(!blocked)throw Error('Address guard');
                    for(const provider of ['local','hermes','claude','grok','codex','chatgpt']){
                      const p={provider};
                      await agentRequest('Save',{...p,model:'fixture',key:'offline-agent-secret',
                        endpoint:'127.0.0.1:11434',webUrl:location.origin+'/branding/patch.png'});
                      const saved=await agentRequest('Get');
                      if(!saved.providers.find(a=>a.provider===provider)?.hasKey||JSON.stringify(saved).includes('offline-agent-secret'))throw Error('key storage');
                      if((await agentRequest('Test',p)).providers[0].status!=='Verified')throw Error('probe');
                      if((await agentRequest('Chat',{...p,prompt:'offline-agent-message'})).text!=='offline response')throw Error('chat');
                    }
                    await agentRequest('Open',{provider:'hermes'});
                    window.aiCheck='pass';
                  } catch(e){window.aiCheck=e.message}
                })()
                """);
            await WaitForPage("!!window.aiCheck",token);
            var aiResult=await core.ExecuteScriptAsync("window.aiCheck");
            if(aiResult!="\"pass\""||agentPanel?.Controls.OfType<Microsoft.Web.WebView2.WinForms.WebView2>().Single().CoreWebView2.Settings.IsWebMessageEnabled!=false)
                throw new Exception("AI browser or bridge failed "+aiResult);
            await core.ExecuteScriptAsync("home.click()");
            await WaitForPage("!window.eccAgentLayout",token);
            Console.WriteLine("AI Agents passed: protected settings, address guard, six offline probes and chats, isolated local web interface.");
            await CheckProfileEdit("Profile Editor",new {profile="Café Updated",capacity=44},token);
            await CheckProfileEdit("Server Manager",new {ram=12},token);
            await core.ExecuteScriptAsync("window.eccProfilesLoaded=undefined");
            core.Reload();
            await WaitForPage("typeof window.eccProfilesLoaded==='boolean'",token);
            if(Directory.GetFiles(Path.Combine(fixture.FullName,"Profiles"),"*.json").Length!=1 ||
               await core.ExecuteScriptAsync("window.eccProfilesLoaded && !eccErrors.length && profiles.length===1 && profiles[0].prefix==='MC3' && profiles[0].profile==='Café Updated' && profiles[0].capacity==44 && profiles[0].editor.s.ram==12 && document.querySelector('#fleet').textContent.includes('Café Updated')")!="true")
                throw new InvalidOperationException("Edited profile did not survive reload.");
            Console.WriteLine("Profile updates passed: Profile Editor, Server Manager, same file, fresh Dashboard.");
            await CheckLibraryChanges(token);
            await CheckConfigEditor(game,original,Path.GetDirectoryName(screenshot!)!,token);
            await CheckMaintenance(fixture,token);
            await CheckCurseForgeSettings(fixture,token);
            await CheckServerControl(fixture,token);
        }
        finally
        {
            if(servers!=null){
                servers.Exiting=true;
                await servers.CloseAsync();
                servers=null;
            }
            if(telemetry!=null){
                var feed=telemetry;
                telemetry=null;
                if(!await feed.CloseAsync())throw new IOException("Smoke recording shutdown was not confirmed. Fixture retained.");
            }
            smokeLifetime.Cancel();
            await Task.Run(()=>RemoveSmokeFixture(root,scratch));
        }
    }

    private async Task CheckLibraryChanges(CancellationToken token)
    {
        var core=view.CoreWebView2;
        foreach(var op in new[]{"rename","remove","restore"}){
            await core.ExecuteScriptAsync("""
                window.libraryButton=t=>Array.from(profilesLibrary.querySelectorAll('button')).find(b=>b.textContent===t)
                openProfileWizard()
                """);
            if(op=="rename"){
                await core.ExecuteScriptAsync("libraryButton('Verify all').click()");
                await WaitForPage("profilesLibrary.textContent.includes('1 reviewed') && !!profilesLibrary.querySelector('.pl-rename-button:enabled')",token);
                await core.ExecuteScriptAsync("""
                    profilesLibrary.querySelector('.pl-rename-button').click()
                    profilesLibrary.querySelector('[aria-label="New prefix for MC3"]').value='MC4'
                    libraryButton('Review rename').click()
                    """);
            }else if(op=="remove"){
                await core.ExecuteScriptAsync("profilesLibrary.querySelector('.remove-profile').click()");
            }else{
                await core.ExecuteScriptAsync("libraryButton('Recovery copies').click()");
                await WaitForPage("!!libraryButton('Restore copy')",token);
                await core.ExecuteScriptAsync("libraryButton('Restore copy').click()");
            }
            var button="document.querySelector('.patch-decision[open] button[value="+op+"]')";
            await WaitForPage("!!"+button+"||!!profilesLibrary.querySelector('output').textContent",token);
            if(await core.ExecuteScriptAsync("!!"+button)!="true")
                throw new InvalidOperationException(op+" blocked: "+await core.ExecuteScriptAsync("profilesLibrary.querySelector('output').textContent"));
            await core.ExecuteScriptAsync("window.oldLibrary=true;"+button+".click()");
            await WaitForPage("(!window.oldLibrary&&window.eccProfilesLoaded)|| (window.oldLibrary&&!profilesLibrary.hasAttribute('aria-busy')&&!!profilesLibrary.querySelector('output').textContent)",token);
            if(await core.ExecuteScriptAsync("!window.oldLibrary&&!eccErrors.length&&"+(op=="remove"?"profiles.length===0":"profiles.length===1&&profiles[0].prefix==='MC4'&&profiles[0].capacity==44"))!="true")
                throw new InvalidOperationException(op+" failed: "+await core.ExecuteScriptAsync("profilesLibrary.querySelector('output')?.textContent"));
            Console.WriteLine("Profile library passed "+op+" and reload.");
        }
    }

    private async Task SmokeTest(string path, CancellationToken token)
    {
        await Task.Delay(650, token);
        var core = view.CoreWebView2;
        if(Environment.GetEnvironmentVariable("ECC_SMOKE_MIRROR")=="1"){
            await core.ExecuteScriptAsync("(()=>{const n=document.createElement('input');n.id='mirrorProbe';n.style.cssText='position:fixed;inset:40% auto auto 40%;width:20vw;height:20vh;z-index:2147483647';document.body.append(n)})()");
            var frame=await MirrorAsync(core,()=>true,null,token);
            if(frame is not [255,216,..])throw new InvalidOperationException("Missing JPEG");
            foreach(var kind in new[]{"down","up","keydown","keyup","text"}){
                await MirrorAsync(core,()=>true,JsonSerializer.SerializeToElement(new{kind,x=.5,y=.5,key="a",code="KeyA",keyCode=65,text="bc",buttons=kind=="down"?1:0}),token);
            }
            if(await core.ExecuteScriptAsync("document.querySelector('#mirrorProbe').value==='abc'")!="true")throw new InvalidOperationException("Mirror keyboard or pointer failed");
            Console.WriteLine("PASS ECC window capture, pointer focus, keyboard and paste.");
            return;
        }
        if(Environment.GetEnvironmentVariable("ECC_DISPLAY_RUN")=="1"){
            await CheckDisplays(path,token);
            return;
        }
        if(Environment.GetEnvironmentVariable("ECC_SMOKE_TRAY")=="1"){
            try{
                StartTray(new Uri(core.Source),true);
                if(!TrayAvailable||trayMenu==null||trayMenu.Items.Count<14)
                    throw new InvalidOperationException("Windows notification area could not register the test icon.");
                HideToTray();
                if(Visible)throw new InvalidOperationException("The tray hide action failed.");
                RestoreFromTray();
                if(!Visible)throw new InvalidOperationException("The tray restore action failed.");
            }finally{StopTray();}
            if(TrayAvailable||trayMenu!=null)throw new InvalidOperationException("Tray cleanup failed.");
            Console.WriteLine("Windows tray passed: registration, menu, hide, restore and release.");
        }
        var result = await core.ExecuteScriptAsync("""
            (() => ({errors:window.eccErrors, size:[innerWidth,innerHeight], title:document.title,
                images:[...document.images].every(i=>i.complete && i.naturalWidth),
                checks:window.eccSmoke?.()}))()
            """);
        Console.WriteLine(result);
        await Task.Delay(200, token);
        await using var stream = StorageInventory.OpenCapture(root,path);
        await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, stream).WaitAsync(token);
        var wizard = await core.ExecuteScriptAsync("""
            (() => {
              const w=document.querySelector('#profileWizard'), next=()=>w.querySelector('[type=submit]').click()
              for(const custom of [false,true]){
                window.openProfileWizard(true)
                if(custom)w.querySelector('.wGames button:last-child').click()
                next()
                const input=(key,v)=>{const el=w.querySelector('[name='+key+']');el.value=v;el.dispatchEvent(new Event('input'))}
                input('directory',custom?'C:\\Preview\\Custom':'C:\\Preview\\Minecraft');input('prefix','MC');next()
                if(!w.querySelector('output').textContent.includes('That prefix is in use.'))return 'duplicate'
                input('prefix',custom?'TEST':'MC2');next()
                if(custom)input('executable','Test.exe')
                next();next();next();next()
                if(w.open)return w.querySelector('h3').textContent+' '+w.querySelector('output').textContent
                profiles.at(-1).nav.click()
                if(desk.hidden||sim!==profiles.at(-1)||sim.id!==(custom?'custom':'mc'))return 'desktop'
                home.click()
              }
              window.openProfileWizard(true)
              return w.open && profiles.length===10 && document.querySelector('#fleet').rows.length===10 && !eccErrors.length
            })()
            """);
        if (wizard != "true") throw new InvalidOperationException("Profile wizard smoke failed " + wizard + await core.ExecuteScriptAsync("eccErrors"));
        await Task.Delay(300, token);
        await using var wizardImage = StorageInventory.OpenCapture(root,Path.Combine(Path.GetDirectoryName(path)!, "Create-Profile-WebView2.png"));
        await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, wizardImage).WaitAsync(token);
        using var document = JsonDocument.Parse(result);
        var report = document.RootElement;
        if (report.GetProperty("errors").GetArrayLength() != 0 || !report.GetProperty("images").GetBoolean() ||
            !report.GetProperty("checks").GetProperty("passed").GetBoolean())
            throw new InvalidOperationException("The rendered desktop failed its smoke checks.");
        await CheckProfileStorage(Path.GetDirectoryName(Path.GetFullPath(path))!,token);
    }
}
