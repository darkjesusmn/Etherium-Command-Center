using Microsoft.Web.WebView2.Core;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    [StructLayout(LayoutKind.Sequential)]
    private struct FrameLimits
    {
        public Point Reserved,MaxSize,MaxPosition,MinTrack,MaxTrack;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct AppBarQuery
    {
        public uint Size;
        public nint Window;
        public uint Callback,Edge;
        public int Left,Top,Right,Bottom;
        public nint Param;
    }

    [DllImport("shell32.dll")]
    private static extern nuint SHAppBarMessage(uint message,ref AppBarQuery query);

    [DllImport("user32.dll")]
    private static extern bool IsIconic(nint hwnd);
    [DllImport("user32.dll")]
    private static extern bool IsZoomed(nint hwnd);
    [DllImport("user32.dll")]
    private static extern bool ShowWindow(nint hwnd,int command);

    internal static Rectangle MaximizeArea(Rectangle monitor,Rectangle work,int hiddenEdge)
    {
        // Leave Explorer's reveal strip exposed without doubling a visible taskbar inset.
        const int strip=2;
        return Rectangle.FromLTRB(
            work.Left-monitor.Left+(hiddenEdge==0&&work.Left==monitor.Left?strip:0),
            work.Top-monitor.Top+(hiddenEdge==1&&work.Top==monitor.Top?strip:0),
            work.Right-monitor.Left-(hiddenEdge==2&&work.Right==monitor.Right?strip:0),
            work.Bottom-monitor.Top-(hiddenEdge==3&&work.Bottom==monitor.Bottom?strip:0));
    }

    private Rectangle? lastMonitor,lastWork;
    private Rectangle maximizeArea;
    private int topGrip;
    protected override void WndProc(ref Message m)
    {
        const int WM_NCCALCSIZE=0x83, WM_NCHITTEST=0x84;
        // Default nonclient painting draws a light bevel over our client-side
        // resize grip. Keep activation bookkeeping without repainting the frame.
        if(topGrip>0 && m.Msg==0x85) { m.Result=0; return; } // WM_NCPAINT
        if(topGrip>0 && m.Msg==0x86) m.LParam=-1; // WM_NCACTIVATE
        if(m.Msg==WM_NCCALCSIZE && m.LParam!=0){
            // Both forms of NCCALCSIZE start with a RECT. Preserve the native sides,
            // bottom and maximized work area. Paint the captionless top grip ourselves.
            int outerTop=Marshal.ReadInt32(m.LParam,4);
            base.WndProc(ref m);
            topGrip=0;
            if(!IsZoomed(m.HWnd) && !IsIconic(m.HWnd)){
                int inset=Marshal.ReadInt32(m.LParam,4)-outerTop;
                if(inset>0){
                    topGrip=inset;
                    Marshal.WriteInt32(m.LParam,4,outerTop);
                    m.Result=0;
                }
            }
            return;
        }
        if(m.Msg==WM_NCHITTEST && topGrip>0){
            int packed=unchecked((int)m.LParam);
            var p=PointToClient(new Point((short)packed,(short)(packed>>16)));
            if(p.Y>=0 && p.Y<topGrip && p.X>=0 && p.X<ClientSize.Width){
                m.Result=p.X<topGrip?13:p.X>=ClientSize.Width-topGrip?14:12; // HTTOPLEFT, HTTOPRIGHT, HTTOP
                return;
            }
        }
        const int WM_GETMINMAXINFO=0x24, WM_SETTINGCHANGE=0x1a, WM_DISPLAYCHANGE=0x7e, WM_DPICHANGED=0x02E0;
        if(m.Msg is WM_SETTINGCHANGE or WM_DISPLAYCHANGE or WM_DPICHANGED)lastMonitor=null;
        base.WndProc(ref m);
        if(m.Msg!=WM_GETMINMAXINFO||m.LParam==0)return;
        var screen=Screen.FromHandle(m.HWnd);
        var monitor=screen.Bounds;
        var work=screen.WorkingArea;
        if(lastMonitor!=monitor||lastWork!=work){
            // During a monitor change the work area can briefly describe the
            // previous display. Keep the native limits until both agree.
            if(work.Width<=0||work.Height<=0||!monitor.Contains(work)){
                lastMonitor=null;
                return;
            }
            var start=Stopwatch.GetTimestamp();
            var query=new AppBarQuery{Size=(uint)Marshal.SizeOf<AppBarQuery>(),Left=monitor.Left,
                Top=monitor.Top,Right=monitor.Right,Bottom=monitor.Bottom};
            const uint ABM_GETAUTOHIDEBAREX=0x0b;
            int hiddenEdges=0;
            var area=MaximizeArea(monitor,work,-1);
            for(int edge=3;edge>=0;edge--){
                query.Edge=(uint)edge;
                if(SHAppBarMessage(ABM_GETAUTOHIDEBAREX,ref query)==0)continue;
                // An appbar on a different edge must not mask the taskbar.
                hiddenEdges|=1<<edge;
                area=Rectangle.Intersect(area,MaximizeArea(monitor,work,edge));
            }
            if(area.Width<=0||area.Height<=0){lastMonitor=null;return;}
            maximizeArea=area;
            lastMonitor=monitor;
            lastWork=work;
            DesktopTrace.Log("DEBUG","Window",$"Maximize area {maximizeArea.Width} x {maximizeArea.Height}, auto-hide edge mask {hiddenEdges}.");
            DesktopTrace.Log("PERF","Window","Read Windows taskbar and work area",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
        var limits=Marshal.PtrToStructure<FrameLimits>(m.LParam);
        limits.MaxPosition=maximizeArea.Location;
        limits.MaxSize=new Point(maximizeArea.Width,maximizeArea.Height);
        Marshal.StructureToPtr(limits,m.LParam,false);
        m.Result=0;
    }

    // Keep WS_THICKFRAME and the system commands so Windows owns native
    // resizing, monitor work areas, snapping and keyboard shortcuts.
    protected override CreateParams CreateParams
    {
        get
        {
            const int WS_CAPTION=0x00C00000;
            var parameters=base.CreateParams;
            parameters.Style &= ~WS_CAPTION;
            return parameters;
        }
    }

    private void AttachWindowFrame(CoreWebView2 core,Uri home,CancellationToken token)
    {
        core.Settings.IsNonClientRegionSupportEnabled=true;
        var expected=home.GetLeftPart(UriPartial.Path);
        bool IsShell(string address)=>Uri.TryCreate(address,UriKind.Absolute,out var page)
            && page.GetLeftPart(UriPartial.Path)==expected;
        bool? lastMaximized=null;
        void Publish(bool force)
        {
            if(token.IsCancellationRequested||view.IsDisposed||WindowState==FormWindowState.Minimized)return;
            bool maximized=WindowState==FormWindowState.Maximized;
            if(!force&&lastMaximized==maximized)return;
            try{
                if(!IsShell(core.Source))return;
                core.PostWebMessageAsJson(maximized
                    ? """{"type":"desktop.frame","maximized":true}"""
                    : """{"type":"desktop.frame","maximized":false}""");
                lastMaximized=maximized;
            }catch(Exception ex) when(ex is COMException or InvalidOperationException){
                DesktopTrace.Log("ERROR","Window","Cannot synchronize the window controls ("+ex.GetType().Name+").");
            }
        }
        void SyncSize(object? sender,EventArgs args)=>Publish(false);
        Resize+=SyncSize;
        view.Disposed+=(_,_)=>Resize-=SyncSize;
        core.NavigationCompleted+=(_,e)=>{if(e.IsSuccess)Publish(true);};
        core.WebMessageReceived+=(_,e)=>{
            if(token.IsCancellationRequested||!IsShell(e.Source))return;
            var command=e.WebMessageAsJson;
            if(command=="\"frame.state\""){Publish(true);return;}
            if(command is not ("\"frame.minimize\"" or "\"frame.toggle\"" or "\"frame.close\""))return;
            // Leave WebView2's callback before triggering WinForms resize/exit handling.
            BeginInvoke(new Action(()=>{
                if(token.IsCancellationRequested||IsDisposed||!IsShell(core.Source))return;
                long start=Stopwatch.GetTimestamp();
                DesktopTrace.Log("DEBUG","Window","Received "+command+" from the ECC header.");
                try{
                    switch(command){
                        case "\"frame.close\"":RequestExit();break;
                        case "\"frame.minimize\"":WindowState=FormWindowState.Minimized;break;
                        default:WindowState=WindowState==FormWindowState.Maximized
                            ? FormWindowState.Normal : FormWindowState.Maximized;break;
                    }
                    DesktopTrace.Log("CONTEXT","Window",command=="\"frame.close\""
                        ?"Requested the normal ECC shutdown review.":"Window state is now "+WindowState+".");
                }catch(Exception ex){
                    DesktopTrace.Log("ERROR","Window","Window command failed ("+ex.GetType().Name+"). "+
                        (command=="\"frame.close\""?"Check for an open shutdown review before retrying Exit ECC from the tray.":
                            "Use Recover window in the ECC tray menu, then retry the window control."));
                }finally{
                    DesktopTrace.Log("PERF","Window","Handled the header command",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
                }
            }));
        };
    }
}
