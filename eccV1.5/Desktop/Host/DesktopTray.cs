using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private NotifyIcon? tray;
    private ContextMenuStrip? trayMenu;
    private FormWindowState trayRestoreState;
    private bool trayDispatching;

    // NotifyIcon.Visible reflects the requested state even without a Windows shell.
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    private static extern nint FindWindow(string className, string? windowName);
    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(nint hwnd);

    private bool TrayAvailable => tray?.Visible == true && FindWindow("Shell_TrayWnd", null) != 0;

    private void StartTray(Uri home,bool test=false)
    {
        if ((screenshot != null && !test) || tray != null || shutdown.IsCancellationRequested) return;
        var timer=Stopwatch.StartNew();
        try
        {
            if (!Environment.UserInteractive || FindWindow("Shell_TrayWnd", null)==0 || Icon==null)
            {
                DesktopTrace.Log("WARN","Tray","Windows notification area unavailable. Using normal taskbar behavior.");
                return;
            }
            var menu=trayMenu=new ContextMenuStrip {
                AccessibleName="Etherium Command Center", ShowImageMargin=false, ShowItemToolTips=false,
                BackColor=Color.FromArgb(8,16,38), ForeColor=Color.FromArgb(234,245,255),
                Renderer=new TrayRenderer()
            };
            ToolStripMenuItem Add(string name,Action action,Color? color=null)
            {
                var item=new ToolStripMenuItem(name) {
                    ForeColor=color??menu.ForeColor, Padding=new Padding(9,5,9,5)
                };
                item.Click+=(_,_)=>{
                    if (shutdown.IsCancellationRequested || IsDisposed) return;
                    try { action(); }
                    catch(Exception ex){TrayFailure(name,ex);}
                };
                menu.Items.Add(item);
                return item;
            }
            var cyan=Color.FromArgb(35,238,255);
            var red=Color.FromArgb(255,119,137);
            // Wait until the notification menu releases focus before activating the form.
            Add("Restore ECC",()=>BeginInvoke(new Action(RestoreFromTray)),cyan);
            var hide=Add("Hide to tray",HideToTray);
            Add("Recover window",()=>DispatchTray(home,"Recover window"));
            menu.Items.Add(new ToolStripSeparator());
            foreach (var page in new[]{"Dashboard","Performance","Profiles","Operations","Discord","AI Agents","Settings"})
                Add(page,()=>DispatchTray(home,page));
            menu.Items.Add(new ToolStripSeparator());
            // Always go through the main page's normal server confirmation and ownership checks.
            Add("Start all…",()=>DispatchTray(home,"Start all"),Color.FromArgb(52,242,160));
            Add("Stop all…",()=>DispatchTray(home,"Stop all"),red);
            menu.Items.Add(new ToolStripSeparator());
            Add("Recovery && exit…",()=>DispatchTray(home,"Maintenance"));
            Add("Exit ECC…",()=>{RestoreFromTray();RequestExit();},red);
            menu.Opening+=(_,e)=>{
                e.Cancel=shutdown.IsCancellationRequested;
                hide.Enabled=Visible && WindowState!=FormWindowState.Minimized;
                DesktopTrace.Log("DEBUG","Tray","Opened the notification area menu.");
            };
            // Explorer uses this label to identify the notification icon to assistive technology.
            tray=new NotifyIcon { Icon=Icon, Text=test?"ECC tray test":"Etherium Command Center · eccV1.5", ContextMenuStrip=menu };
            tray.MouseClick+=(_,e)=>{
                if (e.Button!=MouseButtons.Left || shutdown.IsCancellationRequested) return;
                try { RestoreFromTray(); }
                catch(Exception ex){ TrayFailure("Restore",ex); }
            };
            tray.Visible=true;
            trayRestoreState=WindowState==FormWindowState.Maximized?FormWindowState.Maximized:FormWindowState.Normal;
            Resize+=TrayResize;
            DesktopTrace.Log("PERF","Tray","Registered ECC in the notification area",timer.Elapsed.TotalMilliseconds);
        }
        catch(Exception ex)
        {
            StopTray();
            TrayFailure("Registration",ex);
        }
    }

    private static void TrayFailure(string action,Exception ex) =>
        DesktopTrace.Log("ERROR","Tray",$"{action} failed ({ex.GetType().Name}). Use the ECC window to retry.");

    private bool restoringTray;
    private void TrayResize(object? sender,EventArgs e)
    {
        if (restoringTray || shutdown.IsCancellationRequested) return;
        if (WindowState!=FormWindowState.Minimized) trayRestoreState=WindowState;
        else if (Visible) HideToTray();
    }

    private void HideToTray()
    {
        if (!TrayAvailable || !Visible || shutdown.IsCancellationRequested) return;
        Hide();
        DesktopTrace.Log("CONTEXT","Tray","Hid the desktop. Background server management continues.");
    }

    private void RestoreFromTray()
    {
        if (shutdown.IsCancellationRequested || IsDisposed) return;
        if (restoringTray) return;
        var target=WindowState==FormWindowState.Minimized || !Visible ? trayRestoreState : WindowState;
        restoringTray=true;
        try
        {
            // Show can synchronously raise Resize while WinForms still reports Minimized.
            if (!Visible) Show();
            if (WindowState==FormWindowState.Minimized || IsIconic(Handle))
                ShowWindow(Handle,9); // SW_RESTORE, including the native restore placement
            if (WindowState!=target) WindowState=target;
            // A sliver of the window can remain on a connected display while
            // the entire header is unreachable. Preserve usable spanning layouts.
            if (target==FormWindowState.Normal && !Screen.AllScreens.Any(screen=>{
                var header=Rectangle.Intersect(screen.WorkingArea,new Rectangle(Left,Top,Width,48));
                return header.Width>=120 && header.Height>=24;
            }))
                CenterOnPointerDisplay();
            trayRestoreState=WindowState;
            BringToFront();
            Activate();
            // A hidden WebView host may be active within our UI thread while
            // Explorer still owns the foreground. Respect Windows focus policy.
            if(!SetForegroundWindow(Handle))
                DesktopTrace.Log("DEBUG","Tray","Windows declined foreground activation.");
        }
        finally { restoringTray=false; }
        DesktopTrace.Log("CONTEXT","Tray","Restored the ECC window.");
    }

    private void RecoverTrayWindow()
    {
        if (shutdown.IsCancellationRequested || IsDisposed) return;
        RestoreFromTray();
        CenterOnPointerDisplay();
        DesktopTrace.Log("CONTEXT","Tray","Recentered ECC on the display under the pointer.");
    }

    private void CenterOnPointerDisplay()
    {
        var work=Screen.FromPoint(Cursor.Position).WorkingArea;
        WindowState=FormWindowState.Normal;
        var width=Math.Min(work.Width, Math.Max(Width,MinimumSize.Width));
        var height=Math.Min(work.Height, Math.Max(Height,MinimumSize.Height));
        Bounds=new Rectangle(work.Left+(work.Width-width)/2,work.Top+(work.Height-height)/2,width,height);
        if (Width>work.Width || Height>work.Height) WindowState=FormWindowState.Maximized;
    }

    private async void DispatchTray(Uri home,string action)
    {
        if (trayDispatching || shutdown.IsCancellationRequested || IsDisposed) return;
        trayDispatching=true;
        var timer=Stopwatch.StartNew();
        try
        {
            if (action=="Recover window") RecoverTrayWindow();
            else RestoreFromTray();
            var core=view.CoreWebView2;
            var expected=home.GetLeftPart(UriPartial.Path);
            if (core==null || !Uri.TryCreate(core.Source,UriKind.Absolute,out var source) ||
                source.GetLeftPart(UriPartial.Path)!=expected)
                throw new InvalidOperationException();
            CloseAgentBrowser();
            // Check the page again inside the navigation boundary. No message goes to a provider WebView.
            var script="(()=>{if(location.origin+location.pathname!=="+JsonSerializer.Serialize(expected)+
                "||typeof window.eccTray!=='function')return false;window.eccTray("+JsonSerializer.Serialize(action)+");return true})()";
            if (await core.ExecuteScriptAsync(script)!="true") throw new InvalidOperationException();
            DesktopTrace.Log("CONTEXT","Tray",$"Sent {action} to the main window for review.");
        }
        catch(Exception ex)
        {
            if (!IsDisposed && !shutdown.IsCancellationRequested) TrayFailure(action,ex);
        }
        finally
        {
            trayDispatching=false;
            DesktopTrace.Log("PERF","Tray","Dispatched menu selection",timer.Elapsed.TotalMilliseconds);
        }
    }

    private void StopTray()
    {
        Resize-=TrayResize;
        if (tray==null && trayMenu==null) return;
        try
        {
            if (tray!=null) { tray.Visible=false; tray.ContextMenuStrip=null; }
        }
        finally
        {
            tray?.Dispose();
            tray=null;
            trayMenu?.Dispose();
            trayMenu=null;
        }
        DesktopTrace.Log("CONTEXT","Tray","Removed the notification icon and released its menu.");
    }

    private sealed class TrayRenderer : ToolStripProfessionalRenderer
    {
        protected override void OnRenderToolStripBackground(ToolStripRenderEventArgs e) =>
            e.Graphics.Clear(e.ToolStrip.BackColor);

        protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e)
        {
            if (!e.Item.Selected || !e.Item.Enabled) return;
            var rect=new Rectangle(3,1,e.Item.Width-7,e.Item.Height-3);
            if (rect.Width<10 || rect.Height<10) return;
            using var fill=new SolidBrush(Color.FromArgb(30,43,91));
            using var line=new Pen(Color.FromArgb(35,238,255));
            var previous=e.Graphics.SmoothingMode;
            e.Graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            e.Graphics.FillRoundedRectangle(fill,rect,new Size(5,5));
            e.Graphics.DrawRoundedRectangle(line,rect,new Size(5,5));
            e.Graphics.SmoothingMode=previous;
        }
        protected override void OnRenderSeparator(ToolStripSeparatorRenderEventArgs e)
        {
            using var line=new Pen(Color.FromArgb(52,79,128));
            int y=e.Item.Height/2;
            e.Graphics.DrawLine(line,9,y,e.Item.Width-9,y);
        }
    }
}
