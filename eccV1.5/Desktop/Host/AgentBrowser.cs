using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private Panel? agentPanel;

    private void CloseAgentBrowser()
    {
        var panel = agentPanel;
        agentPanel = null;
        if (panel == null) return;
        panel.Dispose();
        if (!view.IsDisposed) view.Focus();
        DesktopTrace.Log("CONTEXT", "AI browser", "Closed the embedded local interface.");
    }

    private async Task OpenAgentBrowser(string provider, Uri url, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        CloseAgentBrowser();
        var origin = url.GetLeftPart(UriPartial.Authority);
        bool Allowed(string value) => Uri.TryCreate(value, UriKind.Absolute, out var target)
            && target.UserInfo.Length == 0 && target.GetLeftPart(UriPartial.Authority) == origin;
        var started = Stopwatch.GetTimestamp();
        var panel = agentPanel = new Panel { BackColor = Color.Cyan, Padding = new Padding(1), Visible = false };
        var bar = new Panel { Dock = DockStyle.Top, Height = LogicalToDeviceUnits(40), BackColor = Color.FromArgb(13, 22, 55) };
        var title = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.Cyan, AutoEllipsis = true, Text = $"   {provider}   •   Opening local interface…" };
        var browser = new WebView2 { Dock = DockStyle.Fill, DefaultBackgroundColor = view.DefaultBackgroundColor };
        Button ActionButton(string text, Color color) => new() { Dock = DockStyle.Right,
            Width = LogicalToDeviceUnits(90), FlatStyle = FlatStyle.Flat, ForeColor = color, Text = text };
        var reload = ActionButton("Reload", Color.Cyan);
        reload.Enabled = false;
        reload.Click += (_, _) => browser.CoreWebView2.Navigate(url.AbsoluteUri);
        var close = ActionButton("Close", Color.Violet);
        close.Click += (_, _) => CloseAgentBrowser();
        bar.Controls.AddRange([title, reload, close]);
        panel.Controls.AddRange([browser, bar]);
        Controls.Add(panel);
        panel.BringToFront();
        bool Active() => agentPanel == panel && !panel.IsDisposed && !token.IsCancellationRequested;

        // Measure the shell in CSS pixels and scale to the host's current monitor.
        // Only one measurement may be in flight while the window is resizing.
        bool measuring = false, pending = false;
        async void Fit(object? sender, EventArgs args)
        {
            if (measuring) { pending = true; return; }
            measuring = true;
            try
            {
                do
                {
                    pending = false;
                    var json = await view.CoreWebView2.ExecuteScriptAsync(
                        "(()=>{const r=document.querySelector('main').getBoundingClientRect();return [r.top/innerHeight,r.bottom/innerHeight]})()");
                    if (!Active()) return;
                    if (JsonSerializer.Deserialize<double[]>(json) is [var top, var bottom] && bottom > top)
                    {
                        var h = view.Height;
                        panel.Bounds = Rectangle.FromLTRB(0, (int)Math.Ceiling(top*h), view.Width, (int)(bottom*h));
                        panel.Visible = true;
                    }
                } while (pending && Active());
            }
            catch (Exception ex)
            {
                if (Active()) DesktopTrace.Log("ERROR", "AI browser", $"Could not measure the workspace ({ex.GetType().Name}).");
            }
            finally { measuring = false; }
        }
        // The logs can change height without resizing the native window.
        var shell = view.CoreWebView2;
        void ShellResized(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (Active() && e.WebMessageAsJson == "{\"type\":\"agent.layout\"}") Fit(sender, e);
        }
        void ShellLeaving(object? sender, CoreWebView2NavigationStartingEventArgs e) => CloseAgentBrowser();
        shell.WebMessageReceived += ShellResized;
        shell.NavigationStarting += ShellLeaving;
        panel.Disposed += async (_, _) => {
            if (view.IsDisposed || shutdown.IsCancellationRequested) return;
            shell.WebMessageReceived -= ShellResized;
            shell.NavigationStarting -= ShellLeaving;
            try { await shell.ExecuteScriptAsync("window.eccAgentLayout?.disconnect(); delete window.eccAgentLayout"); }
            catch (Exception ex) { DesktopTrace.Log("DEBUG", "AI browser", $"Shell layout observer ended during navigation ({ex.GetType().Name})."); }
        };
        try
        {
            await shell.ExecuteScriptAsync("""
                window.eccAgentLayout?.disconnect();
                window.eccAgentLayout = new ResizeObserver(() => chrome.webview.postMessage({type:'agent.layout'}));
                window.eccAgentLayout.observe(document.querySelector('main'));
                """);
            if (!Active()) return;
            Fit(null, EventArgs.Empty);
            DesktopTrace.Log("DEBUG", "AI browser", "Preparing a separate browser profile without access to the ECC bridge.");
            var requirements = Path.Combine(root, "Requirements");
            using var manifest = JsonDocument.Parse(await File.ReadAllBytesAsync(Path.Combine(requirements, "Windows-x64.json"), token));
            var folder = manifest.RootElement.GetProperty("Groups").EnumerateArray()
                .Select(group => group.GetProperty("Folder").GetString()!)
                .Single(path => path.StartsWith("WebView2/Runtime/", StringComparison.Ordinal));
            var version = Path.GetFileName(folder);
            if (!Version.TryParse(version, out _)) throw new InvalidDataException("Invalid browser version.");
            var runtime = Path.Combine(requirements, "WebView2", "Runtime", version);
            var key = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(provider + "|" + origin)));
            var data = Path.Combine(root, "Desktop", "Host", "Data", "Agents", key);
            var environment = await CoreWebView2Environment.CreateAsync(runtime, data).WaitAsync(token);
            if (!Active()) return;
            await browser.EnsureCoreWebView2Async(environment).WaitAsync(token);
            if (!Active()) return;
            var core = browser.CoreWebView2;
            core.Settings.AreHostObjectsAllowed = false;
            core.Settings.IsWebMessageEnabled = false;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.AreBrowserAcceleratorKeysEnabled = false;
            core.Settings.IsPasswordAutosaveEnabled = false;
            core.Settings.IsGeneralAutofillEnabled = false;
            core.Settings.AreDefaultScriptDialogsEnabled = false;
            core.NewWindowRequested += (_, e) => e.Handled = true;
            core.PermissionRequested += (_, e) => e.State = CoreWebView2PermissionState.Deny;
            core.DownloadStarting += (_, e) => e.Cancel = true;
            core.LaunchingExternalUriScheme += (_, e) => e.Cancel = true;
            core.FrameNavigationStarting += (_, e) => e.Cancel = !Allowed(e.Uri);
            core.NavigationStarting += (_, e) => {
                if (!Allowed(e.Uri))
                {
                    e.Cancel = true;
                    DesktopTrace.Log("WARN", "AI browser", "Blocked navigation outside the configured local interface.");
                    return;
                }
                started = Stopwatch.GetTimestamp();
                title.Text = $"   {provider}   •   Loading…";
            };
            core.NavigationCompleted += (_, e) => {
                if (!Active()) return;
                var success = e.IsSuccess && e.HttpStatusCode < 400;
                title.Text = $"   {provider}   •   " + (success ? origin : "Unable to load the interface. Check the address and reload.");
                DesktopTrace.Log(success ? "PERF" : "ERROR", "AI browser",
                    $"Local interface navigation finished with {e.WebErrorStatus}, HTTP {e.HttpStatusCode}.",
                    Stopwatch.GetElapsedTime(started).TotalMilliseconds);
            };
            reload.Enabled = true;
            core.Navigate(url.AbsoluteUri);
        }
        catch (Exception) when (agentPanel != panel) { }
        catch
        {
            CloseAgentBrowser();
            throw;
        }
    }
}
