using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Diagnostics;
using System.Text.Json;
namespace Ecc.Desktop;

internal sealed partial class ServerChannel
{
    [STAThread]
    public static int Main(string[] args)
    {
        bool resize=args.Length>2&&args[2]=="resize";
        using var host=new Form{ShowInTaskbar=false,Opacity=0,ClientSize=resize?new Size(1920,1080):new Size(1366,768)};
        using var view=new WebView2{Dock=DockStyle.Fill};
        host.Controls.Add(view);
        int result=1;
        host.Shown+=async (_,_)=>{
            try{await Measure(view,args[0],args[1],resize).WaitAsync(TimeSpan.FromSeconds(75));result=0;}
            catch(Exception e){Console.Error.WriteLine(e);}
            finally{host.Close();}
        };
        Application.Run(host);
        return result;
    }

    static async Task MeasureResize(CoreWebView2 core)
    {
        // Deliver input to this private WebView only. Never move the operator's cursor.
        var setup=await core.ExecuteScriptAsync("""
        (()=>{
          if(nativeProfiles)return false
          switchDesktop(profiles.find(p=>p.id==='mc'))
          openTool('Minecraft Mods')
          const win=document.querySelector('.window[data-name="Minecraft Mods"]')
          const body=win.querySelector('.content')
          body.replaceChildren()
          body.classList.add('gt')
          eccModView.catalog(body,{gameId:'mc',provider:'Offline',
            rows:Array.from({length:1450},(_,id)=>({id,name:'Local '+id,version:'1',status:'Installed'}))})
          const rect=()=>{const {x,y,width,height}=win.getBoundingClientRect();return [x,y,width,height]}
          window.resizeTest={win,rect,frames:[],edges:[]}
          return true
        })()
        """);
        if(setup!="true")throw new Exception("Missing resize fixture");
        for(int retry=0;retry<50;retry++){
            await Task.Delay(100);
            if(await core.ExecuteScriptAsync("!!resizeTest.win.querySelector('canvas.mv-scene') && !resizeTest.win.getAnimations().some(a=>a.animationName==='appear')")=="true")break;
        }
        var ready=await core.ExecuteScriptAsync("""
        (()=>{
          const t=resizeTest
          if(!t.win.querySelector('canvas.mv-scene')||!t.win.querySelector('.mv-row'))return false
          t.initial=t.rect()
          function frame(time){t.frames.push(time);t.frame=requestAnimationFrame(frame)}
          t.frame=requestAnimationFrame(frame)
          return true
        })()
        """);
        if(ready!="true")throw new Exception("Missing banner or inventory");
        foreach(string edge in new[]{"e","s","w","n","se","nw","ne","sw"}){
            var pos=JsonSerializer.Deserialize<double[]>(await core.ExecuteScriptAsync(
                "(()=>{const r=resizeTest.win.querySelector('[data-edge="+edge+"]').getBoundingClientRect();return [r.x+r.width/2,r.y+r.height/2]})()"))!;
            int dx=edge.Contains('w')?96:edge.Contains('e')?-96:0;
            int dy=edge.Contains('n')?72:edge.Contains('s')?-72:0;
            Task Mouse(string type,int i)=>core.CallDevToolsProtocolMethodAsync("Input.dispatchMouseEvent",
                JsonSerializer.Serialize(new{type,x=pos[0]+dx*i/24.0,y=pos[1]+dy*i/24.0,button="left",buttons=type=="mouseReleased"?0:1,clickCount=1}));
            await Mouse("mousePressed",0);
            for(int i=1;i<=48;i++){
                await Mouse("mouseMoved",Math.Min(i,48-i));
                await Task.Delay(i==24?60:12);
                if(i==24){
                    var held=await core.ExecuteScriptAsync("resizeTest.rect()");
                    await core.ExecuteScriptAsync("resizeTest.edges.push("+held+")");
                }
            }
            await Mouse("mouseReleased",0);
            await Task.Delay(60);
            var ok=await core.ExecuteScriptAsync("(()=>{const t=resizeTest,box=t.edges.at(-1),d=["+
                Math.Max(dx,0)+","+Math.Max(dy,0)+","+(-Math.Abs(dx))+","+(-Math.Abs(dy))+
                "],end=t.rect();return !t.win.classList.contains('is-dragging')&&t.initial.every((v,i)=>Math.abs(box[i]-v-d[i])<=1&&Math.abs(end[i]-v)<=1)})()");
            if(ok!="true")throw new Exception("Resize mismatch "+edge+" "+await core.ExecuteScriptAsync("[resizeTest.initial,resizeTest.edges.at(-1),resizeTest.rect()]"));
        }
        await core.ExecuteScriptAsync("""
        (()=>{
          const t=resizeTest
          cancelAnimationFrame(t.frame)
          const gaps=t.frames.slice(1).map((time,i)=>time-t.frames[i]).sort((a,b)=>a-b)
          const duration=t.frames.at(-1)-t.frames[0]
          window.probe={mode:'resize',edges:t.edges,initial:t.initial,duration,intervals:gaps.length,
            fps:1000*gaps.length/duration,p95:gaps[Math.ceil(.95*gaps.length)-1],p99:gaps[Math.ceil(.99*gaps.length)-1],
            max:gaps.at(-1),overBudget:gaps.filter(g=>g>1000/60).length}
        })()
        """);
    }

    static async Task Measure(WebView2 view,string fixture,string runtime,bool resize)
    {
        DesktopPreferences.Recording=DesktopTrace.DebugEnabled=true;
        using var trace=new DesktopTrace(fixture,true);
        var rec=new DesktopRecording(fixture);
        var env=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(fixture,"Browser"),DesktopWindow.DesktopBrowserOptions());
        await view.EnsureCoreWebView2Async(env);
        var core=view.CoreWebView2;
        var done=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        core.NavigationCompleted+=(_,e)=>done.TrySetResult(e.IsSuccess);
        core.AddWebResourceRequestedFilter("*",CoreWebView2WebResourceContext.All);
        core.WebResourceRequested+=(_,e)=>{
            if(new Uri(e.Request.Uri).Scheme is "http" or "https")
                e.Response=env.CreateWebResourceResponse(null,403,"Offline","");
        };
        long start=Stopwatch.GetTimestamp();
        core.Navigate(new Uri(Path.Combine(fixture,"index.html")).AbsoluteUri);
        if(!await done.Task)throw new Exception("Navigation failed");
        double load=Stopwatch.GetElapsedTime(start).TotalMilliseconds;
        var process=Process.GetCurrentProcess();
        var before=process.WorkingSet64;
        using var stop=new CancellationTokenSource();
        int batches=0;
        var writer=Task.Run(async ()=>{
            while(!stop.IsCancellationRequested){
                foreach(string level in new[]{"DEBUG","CONTEXT","PERF","ERROR"})
                    DesktopTrace.Log(level,"Phase14","Synthetic load "+batches,1);
                rec.Sample(new{cpu=batches%100});
                batches++;
                await Task.Delay(100);
            }
        });
        JsonElement data=default;
        try{
            if(resize)await MeasureResize(core);
            var started=resize?"true":await core.ExecuteScriptAsync("""
            (()=>{
              if(nativeProfiles||profiles.length!==8)return false
              const intervals=[],latency=[],samples=[],begin=performance.now()
              let prev=begin,action=begin,logs=begin,step=0,lines=0
              const stats=a=>{
                a.sort((x,y)=>x-y)
                const p=q=>+a[Math.floor((a.length-1)*q)].toFixed(2)
                return {n:a.length,p50:p(.5),p95:p(.95),p99:p(.99),max:p(1),overBudget:a.filter(ms=>ms>1000/60).length}
              }
              function frame(){
                try{
                  const now=performance.now()
                  intervals.push(now-prev);prev=now
                  if(now-logs>=100){
                    for(let i=0;i<5;i++)record('Fixture event '+ ++lines,'INFO','Program')
                    logs=now
                  }
                  if(now-action>=450){
                    action=now
                    const label=step%2?'Dashboard':profiles[(step/2)%8].prefix
                    const at=performance.now()
                    if(step%2)home.click()
                    else profiles[(step/2)%8].nav.click()
                    step++
                    const handler=performance.now()-at
                    requestAnimationFrame(()=>{
                      const elapsed=performance.now()-at
                      latency.push(performance.now()-now)
                      samples.push({label,handler,elapsed,priorWork:at-now})
                    })
                  }
                  if(now-begin<12500)requestAnimationFrame(frame)
                  else requestAnimationFrame(()=>window.probe={elapsed:now-begin,frames:stats(intervals),actionToNextFrame:stats(latency),
                    clickToNextFrame:stats(samples.map(s=>s.elapsed)),handlers:stats(samples.map(s=>s.handler)),samples,lines,step})
                }catch(e){window.probe={failure:String(e)}}
              }
              requestAnimationFrame(frame)
              return true
            })()
            """);
            if(started!="true")throw new Exception("Offline preview missing");
            for(int i=0;i<150;i++){
                await Task.Delay(200);
                string raw=await core.ExecuteScriptAsync("window.probe??null");
                if(raw=="null")continue;
                data=JsonSerializer.Deserialize<JsonElement>(raw);
                break;
            }
        }finally{
            stop.Cancel();
            await writer;
            await rec.Finish();
        }
        process.Refresh();
        var recording=JsonSerializer.SerializeToElement(rec.Status(false));
        Console.WriteLine(JsonSerializer.Serialize(new{load,logicalCpu=Environment.ProcessorCount,
            hostBytesBefore=before,hostBytesAfter=process.WorkingSet64,batches,data,journal=DesktopTrace.Health(),
            written=recording.GetProperty("written"),dropped=recording.GetProperty("dropped")}));
        if(!data.TryGetProperty(resize?"intervals":"step",out var n)||n.GetInt32()<(resize?100:16)||recording.GetProperty("written").GetInt64()==0)
            throw new Exception("Incomplete navigation or recording");
    }
}
