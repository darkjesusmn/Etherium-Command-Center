using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace Ecc.Desktop;

// Disposable STA test host. No desktop accounts, listeners or bot connection.
internal static class NativeDiscordProbe
{
    [STAThread]
    public static int Main(string[] args){
        using var host=new Form{ShowInTaskbar=false,Opacity=0,Width=920,Height=700};
        using var view=new WebView2{Dock=DockStyle.Fill};
        host.Controls.Add(view);
        var result=1;
        host.Shown+=async (_,_)=>{
            try{
                await DiscordChannel.NativeProbe(view,args[0],args[1]).WaitAsync(TimeSpan.FromSeconds(35));
                result=0;
            }catch(Exception e){Console.Error.WriteLine(e);}
            finally{host.Close();}
        };
        Application.Run(host);
        return result;
    }
}

internal sealed partial class DiscordChannel
{
    [DllImport("user32.dll")] private static extern IntPtr GetActiveWindow();
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr h,StringBuilder text,int size);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h,int message,IntPtr w,IntPtr l);

    internal static async Task NativeProbe(WebView2 view,string fixture,string runtime){
        using var trace=new DesktopTrace(fixture,true);
        using var cts=new CancellationTokenSource();
        using var bot=new DiscordChannel(fixture,fixture,cts.Token,(_,_,_,_,_)=>throw new Exception("No commands"),null);
        var rule=new Rule(Guid.NewGuid().ToString(),true,"welcome","exact","Test",30);
        bot.loaded=true;
        bot.account=new(new Settings("200000000000000002","!",false,[],[],[],[rule]),"",new());
        var home=new Uri(Path.Combine(fixture,"native.html"));
        File.WriteAllText(home.LocalPath,"""
            <!doctype html><meta charset="utf-8">
            <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'self' 'unsafe-inline'; img-src 'self'; script-src 'self'">
            <link rel="stylesheet" href="embed-editor.css"><script src="embed-editor.js"></script>
            <form><label><textarea>draft</textarea></label></form>
            """);
        var env=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(fixture,"Browser"),
            new CoreWebView2EnvironmentOptions("--disable-background-networking"));
        await view.EnsureCoreWebView2Async(env);
        var core=view.CoreWebView2;
        var loaded=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        core.NavigationStarting+=(_,e)=>e.Cancel=e.Uri!=home.AbsoluteUri;
        core.NavigationCompleted+=(_,e)=>loaded.TrySetResult(e.IsSuccess);
        bot.Attach(core,home);
        core.Navigate(home.AbsoluteUri);
        if(!await loaded.Task)throw new Exception("Native test navigation failed");
        var checkedSlots=await core.ExecuteScriptAsync("""
            (()=>{
              const f=document.querySelector('form')
              const edit=eccEmbedEditor(f,{manual:true,response:f.querySelector('textarea'),botName:'Patch',
                patch:'Config/Branding/patchy.png',channel:()=>'Fixture'})
              const click=s=>f.querySelector(s).click()
              click('.ee-choose[aria-label="Thumbnail"]')
              click('.ee-thumbnail-controls button')
              if(edit.read().thumbnail!=='patch'||edit.read().image)return false
              click('.ee-choose[aria-label="Image"]')
              click('.ee-image-controls button')
              click('.ee-bar button')
              return !edit.validate()&&edit.read().image==='patch'&&edit.read().thumbnail==='patch'&&
                f.querySelector('.ee-clean')!==null&&f.elements.response.value==='draft'
            })()
            """);
        if(checkedSlots!="true")throw new Exception("Native embed slots or clean preview failed");
        // GetActiveWindow is restricted to this test UI thread. Only dismiss the
        // fixture's own SaveFileDialog, never send global keystrokes or save files.
        bool dismissed=false;
        using var timer=new System.Windows.Forms.Timer{Interval=75};
        timer.Tick+=(_,_)=>{
            var handle=GetActiveWindow();
            var title=new StringBuilder(128);
            GetWindowText(handle,title,title.Capacity);
            if(title.ToString()=="Export Discord replies to a new file"&&PostMessage(handle,0x10,0,0)){
                dismissed=true;
                timer.Stop();
            }
        };
        timer.Start();
        var packet=JsonSerializer.Serialize(new {type="discord.request",requestId=19,profile=new {
            op="ExportReplies",expectedRevision=bot.settingsRevision,ids=new[]{rule.id}}});
        await core.ExecuteScriptAsync("window.receipt=null;chrome.webview.addEventListener('message',e=>window.receipt=e.data);chrome.webview.postMessage("+packet+")");
        for(int n=0;n<100;n++){
            await Task.Delay(75);
            if(await core.ExecuteScriptAsync("receipt?.requestId===19&&!receipt.error&&receipt.result.saved===false")=="true"&&dismissed){
                Console.WriteLine("PASS - portable WebView2, independent Patch slots, draft, clean preview and native export cancellation via bridge");
                cts.Cancel();
                return;
            }
        }
        throw new Exception("Native export did not return the cancellation receipt");
    }
}
