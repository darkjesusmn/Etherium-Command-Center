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
            try{await Measure(view,args[0],args[1],resize,args.Length>3&&args[3]=="True",!args.Contains("rec-off")).WaitAsync(TimeSpan.FromSeconds(75));result=0;}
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

    static async Task Measure(WebView2 view,string fixture,string runtime,bool resize,bool traceFrames,bool record)
    {
        DesktopPreferences.Recording=record;
        DesktopTrace.DebugEnabled=true;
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
        // Snapshot only this environment's processes outside the timed loop.
        // CPU on the GPU process is not GPU utilization.
        object Snapshot(){
            var rows=new List<object>();
            void Capture(string role,int id){
                try{
                    using var p=Process.GetProcessById(id);
                    rows.Add(new {role,id,start=p.StartTime.ToUniversalTime(),cpuMs=p.TotalProcessorTime.TotalMilliseconds,
                        workingBytes=p.WorkingSet64,privateBytes=p.PrivateMemorySize64,handles=p.HandleCount});
                }catch(Exception e) when(e is InvalidOperationException or ArgumentException or System.ComponentModel.Win32Exception){
                    rows.Add(new {role,id,missing=e.GetType().Name});
                }
            }
            Capture("Host",Environment.ProcessId);
            foreach(var child in env.GetProcessInfos())Capture(child.Kind.ToString(),child.ProcessId);
            return new {utc=DateTime.UtcNow,rows};
        }
        var initial=Snapshot();
        // Offline trace. Only retain numerical timing and work categories.
        var spans=new List<(string Name,long At,long Duration,int Thread)>();
        var finished=new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        if(traceFrames){
            core.GetDevToolsProtocolEventReceiver("Tracing.tracingComplete").DevToolsProtocolEventReceived+=(_,e)=>finished.TrySetResult(e.ParameterObjectAsJson);
            await core.CallDevToolsProtocolMethodAsync("Tracing.start",JsonSerializer.Serialize(new{
                categories="-*,devtools.timeline,blink.user_timing,v8",transferMode="ReturnAsStream"}));
        }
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
            var started=resize?"true":await core.ExecuteScriptAsync($$$"""
            (()=>{
              if(nativeProfiles||profiles.length!==8)return false
              const intervals=[],latency=[],samples=[],late=[],begin=performance.now()
              let prev=begin,action=begin,logs=begin,step=0,lines=0,afterClick=0
              const stats=a=>{
                a.sort((x,y)=>x-y)
                const p=q=>+a[Math.floor((a.length-1)*q)].toFixed(2)
                return {n:a.length,p50:p(.5),p95:p(.95),p99:p(.99),max:p(1),overBudget:a.filter(ms=>ms>1000/60).length}
              }
              function frame(){
                try{
                  const now=performance.now()
                  const gap=now-prev
                  intervals.push(gap)
                  prev=now
                  // Attribute an interval to its position in the sequence, not a
                  // presumed root cause. No profile text or log contents are stored.
                  if(step)afterClick++
                  if(gap>1000/60)late.push({ms:gap,step,frameAfterClick:step?afterClick:null,ageMs:now-action})
                  if(now-logs>=100){
                    for(let i=0;i<5;i++)record('Fixture event '+ ++lines,'INFO','Program')
                    logs=now
                  }
                  if(now-action>=450){
                    action=now
                    afterClick=0
                    const label=step%2?'Dashboard':profiles[(step/2)%8].prefix
                    if({{{(traceFrames?"true":"false")}}})performance.mark("ECC_NAV")
                    const at=performance.now()
                    if(step%2)home.click()
                    else profiles[(step/2)%8].nav.click()
                    step++
                    const handler=performance.now()-at
                    requestAnimationFrame(()=>{
                      const elapsed=performance.now()-at
                      latency.push(performance.now()-now)
                      const sample={label,handler,elapsed,priorWork:at-now}
                      samples.push(sample)
                      // Include the frame that paints the shortcuts and log history.
                      // Sample inline state only, without forcing layout in the timing loop.
                      requestAnimationFrame(()=>{
                        sample.followUp=performance.now()-at-elapsed
                        sample.restored=!document.querySelector('#shortcuts').style.contentVisibility&&
                          !document.querySelector('#readings').style.contentVisibility&&
                          !logLines.style.contentVisibility&&feed.firstElementChild===logLines&&
                          (label==='Dashboard'?!dashboard.hidden&&channel==='Program':!desk.hidden&&sim.prefix===label)
                        requestAnimationFrame(()=>{
                          sample.historyAttached=!logLines.firstChild||logLines.firstChild.nodeType!==Node.COMMENT_NODE
                        })
                      })
                    })
                  }
                  if(now-begin<12500)requestAnimationFrame(frame)
                  else requestAnimationFrame(()=>window.probe={elapsed:now-begin,frames:stats(intervals),actionToNextFrame:stats(latency),
                    clickToNextFrame:stats(samples.map(s=>s.elapsed)),followUp:stats(samples.map(s=>s.followUp)),
                    handlers:stats(samples.map(s=>s.handler)),samples,late,lines,step})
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
        if(traceFrames){
            await core.CallDevToolsProtocolMethodAsync("Tracing.end","{}");
            using var completed=JsonDocument.Parse(await finished.Task.WaitAsync(TimeSpan.FromSeconds(15)));
            var handle=completed.RootElement.GetProperty("stream").GetString();
            var buffer=new System.Text.StringBuilder();
            try{
                while(buffer.Length<32000000){
                    using var part=JsonDocument.Parse(await core.CallDevToolsProtocolMethodAsync("IO.read",JsonSerializer.Serialize(new{handle,size=524288})));
                    buffer.Append(part.RootElement.GetProperty("data").GetString());
                    if(part.RootElement.GetProperty("eof").GetBoolean())break;
                }
            }finally{await core.CallDevToolsProtocolMethodAsync("IO.close",JsonSerializer.Serialize(new{handle}));}
            using var traceData=JsonDocument.Parse(buffer.ToString());
            foreach(var item in traceData.RootElement.GetProperty("traceEvents").EnumerateArray()){
                var name=item.GetProperty("name").GetString();
                if(name is not ("ECC_NAV" or "UpdateLayoutTree" or "Layout" or "PrePaint" or "Paint" or
                    "FunctionCall" or "MajorGC" or "MinorGC" or "RasterTask" or "Commit" or "Layerize"))continue;
                spans.Add((name,item.GetProperty("ts").GetInt64(),
                    item.TryGetProperty("dur",out var dur)?dur.GetInt64():0,item.GetProperty("tid").GetInt32()));
            }
            if(!data.TryGetProperty("step",out var steps)||spans.Count(s=>s.Name=="ECC_NAV")!=steps.GetInt32())throw new InvalidDataException("Navigation markers missing");
            var rows=spans.Where(s=>s.Name=="ECC_NAV").OrderBy(s=>s.At).Select(mark=>
                spans.Where(s=>s.At>=mark.At&&s.At<mark.At+32000&&s.Duration>100&&
                    (s.Thread==mark.Thread||s.Name=="RasterTask")).OrderBy(s=>s.At)
                  .Select(s=>new{s.Name,offset=s.At-mark.At,us=s.Duration}));
            File.WriteAllText(Path.Combine(fixture,"frame-costs.json"),JsonSerializer.Serialize(rows));
        }
        process.Refresh();
        var recording=JsonSerializer.SerializeToElement(rec.Status(false));
        Console.WriteLine(JsonSerializer.Serialize(new{load,record,initial,final=Snapshot(),logicalCpu=Environment.ProcessorCount,
            hostBytesBefore=before,hostBytesAfter=process.WorkingSet64,batches,data,journal=DesktopTrace.Health(),
            written=recording.GetProperty("written"),dropped=recording.GetProperty("dropped")}));
        if(!data.TryGetProperty(resize?"intervals":"step",out var n)||n.GetInt32()<(resize?100:16)||(recording.GetProperty("written").GetInt64()>0)!=record)
            throw new Exception("Incomplete navigation or recording");
        if(!resize&&(data.GetProperty("samples").GetArrayLength()!=n.GetInt32()||
            data.GetProperty("samples").EnumerateArray().Any(s=>!s.TryGetProperty("restored",out var ready)||!ready.GetBoolean()||
                !s.TryGetProperty("historyAttached",out var history)||!history.GetBoolean())))
            throw new Exception("Navigation did not restore its destination, shortcuts, readings and active log by the second frame callback or history by the third.");
    }
}
