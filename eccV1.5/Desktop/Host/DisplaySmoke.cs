using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private async Task CheckDisplays(string path,CancellationToken token)
    {
        var core=view.CoreWebView2;
        var timer=Stopwatch.StartNew();
        var folder=Path.GetDirectoryName(path)!;
        void Report(string kind,string text){
            Console.WriteLine(text);
            DesktopTrace.Log(kind,"Display fixture",text,timer.Elapsed.TotalMilliseconds);
        }
        try{
            if(core.Settings.IsWebMessageEnabled || screenshot==null)throw new InvalidOperationException("Simulation required.");
            Report("DEBUG","Starting isolated display run.");
            view.ZoomFactor=1;
            int n=0;
            foreach(var screen in Screen.AllScreens.OrderByDescending(s=>s.Primary)){
                var r=screen.WorkingArea;
                Bounds=new Rectangle(r.X+12,r.Y+12,Math.Min(1584,r.Width-24),Math.Min(960,r.Height-24));
                Opacity=1;
                await Task.Delay(850,token);
                var layout=await core.ExecuteScriptAsync("({ratio:devicePixelRatio,width:innerWidth,height:innerHeight,overflow:document.documentElement.scrollWidth-innerWidth,errors:eccErrors.length})");
                Report("CONTEXT",$"Display {++n} {screen.DeviceName} DPI {DeviceDpi} {layout}");
                using var doc=JsonDocument.Parse(layout);
                if(Screen.FromHandle(Handle).DeviceName!=screen.DeviceName || doc.RootElement.GetProperty("errors").GetInt32()!=0 ||
                    Math.Abs(doc.RootElement.GetProperty("ratio").GetDouble()-DeviceDpi/96d)>.02)
                    throw new InvalidOperationException("Display placement, scaling or page failed.");
                await using var file=StorageInventory.OpenCapture(root,Path.Combine(folder,$"Display-{n}.png"));
                await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png,file).WaitAsync(token);
            }
            await core.ExecuteScriptAsync("""
                window.runFrames=[]
                window.runLast=0
                function measureFrame(t){
                  if(runLast)runFrames.push(t-runLast)
                  runLast=t
                  requestAnimationFrame(measureFrame)
                }
                requestAnimationFrame(measureFrame)
                """);
            using var proc=Process.GetCurrentProcess();
            for(int i=0;i<180;i++){
                var result=await core.ExecuteScriptAsync($$"""
                  (()=>{
                    const p=profiles[{{i}}%profiles.length]
                    switchDesktop(p)
                    bringTool('Log Explorer')
                    for(let j=0;j<40;j++)record('Display test '+j,'INFO',p.name)
                    updateChat()
                    return !desk.hidden && sim===p && !eccErrors.length
                  })()
                  """);
                if(result!="true")throw new InvalidOperationException("Desktop navigation failed.");
                await Task.Delay(600,token);
                if(await core.ExecuteScriptAsync("(()=>{shortcuts['Log Explorer'].click();home.click();return !dashboard.hidden&&!eccErrors.length})()")!="true")
                    throw new InvalidOperationException("Dashboard return failed.");
                await Task.Delay(400,token);
                if(i%30==29){
                    var stats=await core.ExecuteScriptAsync("""
                        (()=>{const a=runFrames.splice(0).sort((a,b)=>a-b)
                        return {frames:a.length,p95:a[Math.floor(a.length*.95)],max:a.at(-1),over17:a.filter(t=>t>17).length,dom:document.getElementsByTagName('*').length,logs:logs.length,errors:eccErrors.length}})()
                        """);
                    proc.Refresh();
                    Report("PERF",$"Cycles {i+1} hostHandles {proc.HandleCount} hostPrivateBytes {proc.PrivateMemorySize64} {stats}");
                }
            }
        }catch(Exception ex){Report("ERROR",$"Display fixture interrupted ({ex.GetType().Name}). Check the last reported display, scaling and page errors before rerunning.");throw;}
        finally{Opacity=0;Report("PERF","Display fixture released.");}
    }
}
