using Microsoft.Web.WebView2.Core;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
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
                    DesktopTrace.Log("ERROR","Window","Window command failed ("+ex.GetType().Name+").");
                }finally{
                    DesktopTrace.Log("PERF","Window","Handled the header command",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
                }
            }));
        };
    }
}
