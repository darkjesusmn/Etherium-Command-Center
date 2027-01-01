using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Text.Json;
namespace Ecc.Desktop;
internal sealed partial class ServerChannel
{
    [STAThread]
    public static int Main(string[] args){
        using var host=new Form{ShowInTaskbar=false,Opacity=0,ClientSize=new Size(1366,768)};
        using var view=new WebView2{Dock=DockStyle.Fill};
        host.Controls.Add(view);
        var result=1;
        host.Shown+=async (_,_)=>{
            try{
                await Probe(view,args[0],args[1]).WaitAsync(TimeSpan.FromSeconds(60));
                result=0;
            }catch(Exception e){Console.Error.WriteLine(e);}
            finally{host.Close();}
        };
        Application.Run(host);
        return result;
    }

    private static async Task Probe(WebView2 view,string fixture,string runtime){
        static void Check(bool ok,string why){if(!ok)throw new Exception(why);}
        static JsonElement Json(object x)=>JsonSerializer.SerializeToElement(x);
        using var cts=new CancellationTokenSource();
        using(var trace=new DesktopTrace(fixture,true))
        using(var server=new ServerChannel(fixture,fixture,cts.Token)){
            var revision=new string('A',64);
            long now=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            var target=new MaintenanceTarget("ABC",revision,54,now-60000,"54:500");
            var input=Json(new{prefix="*",minutes=5,due=now,targets=new[]{new{prefix="ABC",revision,pid=54,started=target.Started,gameIdentity=target.GameIdentity}}});
            CheckReview(input,[target]);
            foreach(var t in new MaintenanceTarget[][]{[],[target with {Pid=55}],[target with {Started=now}],
                    [target with {Revision=new string('B',64)}],[target with {GameIdentity="54:510"}],[target,target with {Prefix="NEW"}]}){
                bool rejected=false;
                try{CheckReview(input,t);}catch(InvalidOperationException){rejected=true;}
                Check(rejected,"Changed launch accepted");
            }
            var history=new PerformanceHistory(fixture,()=>now);
            server.History=history;
            for(int i=20;i>0;i--){
                long stamp=now-i*100;
                history.Observe(Json(new{servers=new[]{new{prefix="ABC",profileRevision=revision,started=target.Started,
                    online=true,pid=54,tree=new{time=stamp,cpu=30,ram=4.0}}}}));
                now+=5;
            }
            history.Sample(Json(new{cpu=65,ram=11,ramTotal=16}),null);
            await history.Finish();
            var week=history.Query("ABC","week",revision);
            Check(ResourcePlanning.Project([week],history.CurrentHost,now).warning,"Pressure missed");
            Check(ResourcePlanning.Project([week],new(now,10,1,32),now) is {warning:false,cpu:30,ram:4},"False pressure");
            Check(ResourcePlanning.Project([week,week],history.CurrentHost,now) is {warning:true,cpu:60,ram:8},"Independent peaks");
            Check(ResourcePlanning.Project([week],history.CurrentHost,now+5001).confidence=="Insufficient","Stale host");
            var missing=history.Query("ABC","week",new string('C',64));
            Check(ResourcePlanning.Project([week,missing],history.CurrentHost,now).ram==null,"Partial multi-profile sum");
            var home=new Uri(Path.Combine(fixture,"probe.html"));
            File.WriteAllText(home.LocalPath,"""
                <!doctype html><meta charset=utf-8><title>Offline history probe</title>
                <script>
                  window.frameTimes=[]
                  requestAnimationFrame(function measure(t){frameTimes.push(t);requestAnimationFrame(measure)})
                  window.tasks=[]
                  new PerformanceObserver(entries=>tasks.push(...entries.getEntries().map(e=>[e.startTime,e.duration]))).observe({type:'longtask'})
                  window.longFrames=[]
                  if(PerformanceObserver.supportedEntryTypes.includes('long-animation-frame')){
                    new PerformanceObserver(entries=>{
                      for(const e of entries.getEntries())longFrames.push({at:e.startTime,duration:e.duration,
                        layout:e.styleAndLayoutStart?Math.round(e.startTime+e.duration-e.styleAndLayoutStart):null,
                        scripts:e.scripts.map(s=>[s.sourceFunctionName,s.duration])})
                    }).observe({type:'long-animation-frame'})
                  }
                </script>
                <link rel="stylesheet" href="desktop.css"><link rel="stylesheet" href="planning.css"><script src="history.js"></script>
                <header><strong>Performance</strong><button>Host</button><button>History</button></header>
                <section class="p12"></section><aside>Live logs</aside><footer>Offline test</footer>
                """);
            var options=DesktopWindow.DesktopBrowserOptions();
            options.AdditionalBrowserArguments=(options.AdditionalBrowserArguments+" --disable-background-networking").Trim();
            Console.WriteLine("Offline probe renderer options: "+options.AdditionalBrowserArguments);
            var env=await CoreWebView2Environment.CreateAsync(runtime,Path.Combine(fixture,"Browser"),options);
            await view.EnsureCoreWebView2Async(env);
            var core=view.CoreWebView2;
            var loaded=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            core.NavigationStarting+=(_,e)=>e.Cancel=e.Uri!=home.AbsoluteUri;
            core.NavigationCompleted+=(_,e)=>loaded.TrySetResult(e.IsSuccess);
            int dispatches=0;
            server.maintenance=new MaintenancePlan(fixture,(_,_)=>{
                dispatches++;
                return Task.FromResult(new MaintenanceResult(true,"Fixture"));
            },()=>now);
            server.Attach(core,home);
            core.Navigate(home.AbsoluteUri);
            Check(await loaded.Task,"Navigation failed");
            await core.ExecuteScriptAsync("window.replies={};chrome.webview.addEventListener('message',e=>replies[e.data.requestId]=e.data)");
            int id=0;
            async Task<JsonElement> Ask(object profile,bool ok=true){
                var packet=JsonSerializer.Serialize(new {type="server.planning",requestId=++id,profile});
                await core.ExecuteScriptAsync("chrome.webview.postMessage("+packet+")");
                for(int n=0;n<100;n++){
                    await Task.Delay(20);
                    var value=await core.ExecuteScriptAsync("replies["+id+"]");
                    if(value=="null")continue;
                    using var doc=JsonDocument.Parse(value);
                    Check(doc.RootElement.GetProperty("ok").GetBoolean()==ok,"Bridge reply "+id);
                    return ok?doc.RootElement.GetProperty("result").Clone():default;
                }
                throw new Exception("No response");
            }
            Check((await Ask(new{op="List"})).ValueKind==JsonValueKind.Null,"Unexpected prior plan");
            var plot=await Ask(new{op="History",prefix="ABC",range="day"});
            Check(plot.GetProperty("points").GetArrayLength()==96,"Missing day");
            var advice=await Ask(new{op="Capacity",targets=new[]{new{prefix="ABC",revision}}});
            Check(advice.GetProperty("warning").GetBoolean(),"No warning through WebView");
            await Ask(new{op="History",prefix="../",range="hour"},false);
            await Ask(new{op="Capacity",targets=new[]{new{prefix="ABC",revision},new{prefix="ABC",revision}}},false);
            var plan=await server.maintenance.HandleAsync("Schedule",input,[target],cts.Token);
            Check(server.Working&&server.Busy&&!server.CanLeaveServers&&server.UpdateBlocker()!=null,"No scheduler exclusion");
            for(int n=0;n<60&&dispatches==0;n++)await Task.Delay(50);
            Check(dispatches==1,"Expected one simulated dispatch");
            await Ask(new{op="Cancel",id="stale"},false);
            var end=await Ask(new{op="Cancel",id=plan!.id});
            Check(end.GetProperty("status").GetString()=="Cancelled"&&!server.Working,"Cancel");
            await Task.Delay(550);
            Check(dispatches==1&&server.worker==null,"Dispatched after cancellation or opened server pipe");
            // Run the real portable recorder, timeline collector and native bridge concurrently.
            // No hardware queries, game profiles, external services or persistent settings.
            var capture=new DesktopRecording(fixture);
            var active=new PerformanceHistory(fixture);
            server.History=active;
            DesktopPreferences.Recording=true;
            try{
                // Include idle WebView startup and the first history render in the same trace.
                Check(await core.ExecuteScriptAsync("""
                    window.historyPending=new Map()
                    window.sampleId=1000
                    window.historyReplies=0
                    chrome.webview.addEventListener('message',({data:r})=>{
                      if(!historyPending.has(r.requestId))return
                      const done=historyPending.get(r.requestId)
                      historyPending.delete(r.requestId)
                      if(r.ok)historyReplies++
                      done(r.result)
                    })
                    window.planningRequest=(op,args)=>new Promise(resolve=>{
                      const requestId=++sampleId
                      historyPending.set(requestId,resolve)
                      chrome.webview.postMessage({type:'server.planning',requestId,profile:{...args,op}})
                    })
                    window.openedAt=performance.now()
                    eccHistoryView(document.querySelector('.p12'),[{prefix:'ABC',profile:'Fixture'}])
                    true
                    """)=="true","Native history page could not start");
                var loop=System.Diagnostics.Stopwatch.StartNew();
                for(int i=0;i<24;i++){
                    // The earlier high-pressure check can share this same minute. Set a higher peak.
                    var sample=Json(new{cpu=70+i,ram=4,ramTotal=16,cpuTemp=45,gpuTemp=60});
                    active.Sample(sample,null);
                    capture.Sample(sample);
                    await core.ExecuteScriptAsync("document.querySelector('[data-history=refresh]').click()");
                    await Task.Delay(Math.Max(1,(i+1)*500-(int)loop.ElapsedMilliseconds));
                }
                var measured=JsonSerializer.Deserialize<JsonElement>(await core.ExecuteScriptAsync("""
                    (()=>{
                      const samples=frameTimes.slice(1).map((n,i)=>n-frameTimes[i])
                      const v=samples.slice().sort((a,b)=>a-b)
                      const active=samples.filter((n,i)=>frameTimes[i+1]>=openedAt)
                      return {frames:v.length,p95:v[Math.floor(v.length*.95)],worst:v.at(-1),worstAfterOpen:Math.max(...active),tasks,longFrames,openedAt,
                        slowestRelativeToOpenMs:frameTimes[samples.indexOf(v.at(-1))+1]-openedAt,
                        overBudgetAfterOpen:samples.filter((n,i)=>n>16.67&&frameTimes[i+1]>=openedAt).length,
                        overBudget:v.filter(n=>n>16.67).length,historyReplies,pending:historyPending.size,
                        rendered:!!document.querySelector('.p12-chart circle')}
                    })()
                    """));
                var state=Json(capture.Status(false));
                Console.WriteLine($"Hidden WebView2 timing {measured}, REC writes {state.GetProperty("written")}, drops {state.GetProperty("dropped")}");
                Check(measured.GetProperty("rendered").GetBoolean()&&measured.GetProperty("historyReplies").GetInt32()>=24&&
                    measured.GetProperty("pending").GetInt32()==0,"Incomplete native history requests");
                Check(state.GetProperty("written").GetInt32()>=5&&state.GetProperty("dropped").GetInt32()==0&&
                    state.GetProperty("eventCount").GetInt32()>0,"Recorder failed to drain diagnostics");
            }finally{
                await Task.WhenAll(capture.Finish(),active.Finish());
                DesktopPreferences.Recording=false;
            }
            var restored=new PerformanceHistory(fixture);
            await restored.Finish();
            Check(restored.Query("","hour").points.Any(p=>p?.cpu==93),"Concurrent checkpoint lost the peak");
            cts.Cancel();
        }
        var journal=string.Join("\n",Directory.GetFiles(Path.Combine(fixture,"Logs","Desktop"),"*.log",SearchOption.AllDirectories).Select(File.ReadAllText));
        foreach(var level in new[]{"DEBUG","CONTEXT","ERROR","PERF"})
            Check(journal.Contains("["+level+"] Resource planning")&&journal.Contains("["+level+"] Maintenance"),"Missing "+level);
        Console.WriteLine("PASS portable WebView2 history, capacity, incomplete evidence, pressure, stale launch, operation guard, scheduler, cancellation and four logging categories.");
    }
}
