using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

// PDH query handles belong to the sampling thread. AI probes never hold that thread.
internal sealed class PerformanceFeed
{
    private readonly DesktopRecording recorder;
    internal PerformanceHistory History { get; }
    internal object RecordingStatus=>recorder.Status();
    internal bool RecordingIdle=>recorder.Idle;
    private readonly object sampleGate=new();
    internal void RetryRecording()=>recorder.Retry();
    private object? ai;
    private int pending;
    private readonly CancellationTokenSource stop = new();
    private readonly Task hostLoop, aiLoop;
    private readonly string? sensorWorker;
    private Task setup=Task.CompletedTask;
    private volatile string sensorStatus="Ready for diagnostics";
    internal void SetupSensors()
    {
        // Both launch and close are serialized by the desktop dispatcher.
        if(sensorWorker==null || !setup.IsCompleted || stop.IsCancellationRequested)return;
        sensorStatus="Checking bundled installer";
        setup=Task.Run(async ()=>{
            var clock=Stopwatch.StartNew();
            DesktopTrace.Log("CONTEXT","Performance","CPU sensor setup requested");
            try{
                var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe")){
                    UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,
                    StandardOutputEncoding=System.Text.Encoding.UTF8,WorkingDirectory=Environment.SystemDirectory
                };
                foreach(var arg in new[]{"-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",sensorWorker})info.ArgumentList.Add(arg);
                using var process=Process.Start(info)??throw new InvalidOperationException();
                var drain=process.StandardError.BaseStream.CopyToAsync(Stream.Null);
                string? outcome=null;
                while(await process.StandardOutput.ReadLineAsync() is string line){
                    if(line.StartsWith("STEP ")){
                        sensorStatus=line[5..];
                        DesktopTrace.Log("DEBUG","Performance",sensorStatus);
                    }else if(line.StartsWith("DONE ")||line.StartsWith("ERROR "))outcome=line;
                }
                await process.WaitForExitAsync();
                await drain;
                var success=process.ExitCode==0 && outcome?.StartsWith("DONE ")==true;
                sensorStatus=success?outcome![5..]:outcome?.StartsWith("ERROR ")==true?outcome[6..]:"Sensor installer outcome unavailable";
                DesktopTrace.Log(success?"CONTEXT":"ERROR","Performance",sensorStatus);
            }catch(Exception ex){sensorStatus="Sensor setup worker unavailable";Failure("Sensor setup",ex);}
            finally{DesktopTrace.Log("PERF","Performance","Sensor setup worker finished",clock.Elapsed.TotalMilliseconds);}
        });
    }
    internal PerformanceFeed(string root, CoreWebView2 core, Uri home,string? captureRoot=null)
    {
        recorder=new DesktopRecording(captureRoot??root);
        History=new PerformanceHistory(captureRoot??root);
        if(captureRoot==null)sensorWorker=Path.Combine(root,"Desktop","PerformanceSensors.ps1");
        var ui=SynchronizationContext.Current ?? throw new InvalidOperationException("Desktop dispatcher unavailable");
        var origin=home.GetLeftPart(UriPartial.Authority);
        var token=stop.Token;
        void Publish(string json)
        {
            if(Interlocked.Exchange(ref pending,1)!=0)return;
            ui.Post(_=>{
                try{
                    if(!token.IsCancellationRequested && Uri.TryCreate(core.Source,UriKind.Absolute,out var page)
                        && page.GetLeftPart(UriPartial.Authority)==origin)
                        core.PostWebMessageAsJson(json);
                }catch(Exception ex){Failure("Telemetry delivery",ex);}
                finally{Volatile.Write(ref pending,0);}
            },null);
        }
        DesktopTrace.Log("CONTEXT","Performance","Targeting two host samples per second. Local AI checks run independently every three seconds.");
        aiLoop=Task.Run(()=>ProbeAi(captureRoot??root,token));
        hostLoop=Task.Factory.StartNew(()=>Collect(root,Publish,token),CancellationToken.None,
            TaskCreationOptions.LongRunning,TaskScheduler.Default);
    }
    static void Failure(string source, Exception ex) =>
        DesktopTrace.Log("ERROR","Performance",source+" failed ("+ex.GetType().Name+"). Missing readings will remain unavailable.");
    async Task ProbeAi(string root,CancellationToken token)
    {
        try{
            using var monitor=new AiMetrics(root);
            int count=0;
            while(!token.IsCancellationRequested){
                if(!DesktopPreferences.MonitorAi){
                    Volatile.Write(ref ai,null);
                    await Task.Delay(1000,token).ConfigureAwait(false);
                    continue;
                }
                var timer=Stopwatch.StartNew();
                try{
                    Volatile.Write(ref ai,await monitor.SampleAsync(token).ConfigureAwait(false));
                    if(count++%10==0)DesktopTrace.Log("PERF","Performance","Local AI status check completed",timer.Elapsed.TotalMilliseconds);
                }catch(Exception ex) when(!token.IsCancellationRequested){
                    Volatile.Write(ref ai,null);
                    if(count++%10==0)Failure("Local AI check",ex);
                }
                await Task.Delay(3000,token).ConfigureAwait(false);
            }
        }catch(OperationCanceledException) when(token.IsCancellationRequested){}
        catch(Exception ex){Failure("AI sampler",ex);}
    }
    void Collect(string root, Action<string> publish,CancellationToken token)
    {
        var eccDrive=Path.GetPathRoot(root)?.TrimEnd('\\').ToUpperInvariant();
        int count=0,errors=0;
        double max=0;
        while(!token.IsCancellationRequested){
            try{
                using var sampler=new PerformanceSampler(root);
                while(!token.IsCancellationRequested){
                    var timer=Stopwatch.StartNew();
                    var host=JsonSerializer.SerializeToElement(sampler.Sample());
                    History.Sample(host,eccDrive);
                    lock(sampleGate){
                        if(token.IsCancellationRequested)break;
                        recorder.Sample(host,eccDrive);
                    }
                    publish(JsonSerializer.Serialize(new {type="performance.sample",time=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),
                        host,eccDrive,sensorStatus,sensorBusy=!setup.IsCompleted,sensorEnabled=sensorWorker!=null,
                        recording=recorder.Status(false),ai=DesktopPreferences.MonitorAi?Volatile.Read(ref ai):null}));
                    errors=0;
                    max=Math.Max(max,timer.Elapsed.TotalMilliseconds);
                    if(DesktopPreferences.Verbose)DesktopTrace.Log("DEBUG","Performance","Sample collected on the dedicated hardware worker",timer.Elapsed.TotalMilliseconds);
                    if(++count==1 || count%60==0){
                        DesktopTrace.Log("PERF","Performance",$"Delivered {count} host samples since startup. Slowest collection this interval",max);
                        max=0;
                    }
                    if(token.WaitHandle.WaitOne((int)Math.Max(50,500-timer.ElapsedMilliseconds)))break;
                }
            }catch(Exception ex){
                if(errors++%10==0)Failure("Host collector",ex);
                if(token.WaitHandle.WaitOne(3000))break;
            }
        }
    }
    internal async Task CloseAsync()
    {
        await stop.CancelAsync();
        await setup;
        // Close admission after any in-flight sample. Hardware cleanup must
        // never hold the recording directory lock while the writer is idle.
        var timer=Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG","Performance","Closing recording and sampler workers in parallel.");
        var recording=Task.Run(()=>{lock(sampleGate)return recorder.Finish();});
        async Task Drain(){
            try{
                await Task.WhenAll(hostLoop,aiLoop,recording,History.Finish()).ConfigureAwait(false);
                DesktopTrace.Log("CONTEXT","Performance","Recording and sampler workers stopped.");
            }
            catch(Exception ex){Failure("Sampler shutdown",ex);}
            finally{stop.Dispose();}
        }
        var drain=Drain();
        if(await Task.WhenAny(drain,Task.Delay(2000))!=drain){
            if(!recording.IsCompletedSuccessfully)DesktopTrace.Log("ERROR","Performance","Recording did not finish before the shutdown deadline.");
            if(!hostLoop.IsCompleted||!aiLoop.IsCompleted)DesktopTrace.Log("WARN","Performance","A background sampler was still stopping when the desktop closed.");
        }
        DesktopTrace.Log("PERF","Performance","Recording and sampler shutdown wait",timer.Elapsed.TotalMilliseconds);
    }
}
