using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    // Capture only ECC's web surface. Never inject Windows-wide input or accept
    // a protocol method, script, or host path from a browser.
    private async Task<byte[]?> MirrorAsync(CoreWebView2 core,Func<bool> active,JsonElement? input,CancellationToken ct)
    {
        var done=new TaskCompletionSource<byte[]?>(TaskCreationOptions.RunContinuationsAsynchronously);
        BeginInvoke(new Action(async ()=>{
            try{
                ct.ThrowIfCancellationRequested();
                if(!active()||!view.Visible||WindowState==FormWindowState.Minimized){
                    if(input.HasValue)throw new InvalidOperationException();
                    done.TrySetResult(null);return;
                }
                if(input is not JsonElement data){
                    using var bytes=new MemoryStream();
                    await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Jpeg,bytes);
                    done.TrySetResult(active()?bytes.ToArray():null);return;
                }
                string Read(string field,int max){
                    if(!data.TryGetProperty(field,out var p))return "";
                    if(p.ValueKind!=JsonValueKind.String||p.GetString()!.Length>max)throw new JsonException();
                    return p.GetString()!;
                }
                double Number(string field,double min,double max,bool required=false){
                    if(!required&&!data.TryGetProperty(field,out _))return 0;
                    if(!data.TryGetProperty(field,out var p)||p.ValueKind!=JsonValueKind.Number||
                        !p.TryGetDouble(out var n)||!double.IsFinite(n)||n<min||n>max)throw new JsonException();
                    return n;
                }
                var kind=Read("kind",10);
                var modifiers=(int)Number("modifiers",0,15);
                Task Send(string method,object args)=>core.CallDevToolsProtocolMethodAsync("Input."+method,JsonSerializer.Serialize(args));
                if(kind=="text"){
                    await Send("insertText",new{text=Read("text",2048)});
                }else if(kind is "keydown" or "keyup"){
                    var key=Read("key",48);
                    var code=Read("code",48);
                    var vk=(int)Number("keyCode",0,255);
                    var text=kind=="keydown"&&(modifiers&7)==0?(key=="Enter"?"\r":key.Length==1?key:""):"";
                    await Send("dispatchKeyEvent",new{type=kind=="keydown"?"keyDown":"keyUp",key,code,modifiers,text,windowsVirtualKeyCode=vk});
                }else{
                    var type=kind switch{"down"=>"mousePressed","up"=>"mouseReleased","move"=>"mouseMoved","wheel"=>"mouseWheel",_=>throw new JsonException()};
                    var scale=view.ZoomFactor*DeviceDpi/96d;
                    var x=Number("x",0,1,true)*view.ClientSize.Width/scale;
                    var y=Number("y",0,1,true)*view.ClientSize.Height/scale;
                    var button=(int)Number("button",0,2) switch{1=>"middle",2=>"right",_=>"left"};
                    if(kind=="wheel")await Send("dispatchMouseEvent",new{type,x,y,modifiers,deltaX=Number("deltaX",-10000,10000),deltaY=Number("deltaY",-10000,10000)});
                    else await Send("dispatchMouseEvent",new{type,x,y,modifiers,button=kind=="move"?"none":button,buttons=(int)Number("buttons",0,7),clickCount=kind=="move"?0:Math.Max(1,(int)Number("clickCount",0,3))});
                }
                done.TrySetResult(null);
            }catch(Exception ex){done.TrySetException(ex);}
        }));
        return await done.Task.WaitAsync(ct).ConfigureAwait(false);
    }
}
