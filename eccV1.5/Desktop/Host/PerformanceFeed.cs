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
    internal DesktopRecording.Summary RecordingSummary=>recorder.OwnerStatus();
    internal bool RecordingIdle=>recorder.Idle;
    private readonly object sampleGate=new();
    internal async Task<bool> StopRecordingForUpdateAsync(CancellationToken token)
    {
        int failures=recorder.FailedStops;
        // Serialize admission with the sampler. Leave the saved startup preference intact.
        lock(sampleGate){
            DesktopPreferences.Recording=false;
            recorder.Retry();
        }
        using var deadline=CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(TimeSpan.FromSeconds(15));
        try{
            while(!recorder.Idle)await Task.Delay(50,deadline.Token);
            return recorder.FailedStops==failures;
        }catch(OperationCanceledException){return false;}
    }
    internal void RetryRecording()=>recorder.Retry();
    private object? ai;
    private int pending;
    private readonly CancellationTokenSource stop = new();
    private readonly Task hostLoop, aiLoop;
    private readonly string? sensorWorker;
    private Task setup=Task.CompletedTask;
    private static int setupRequest;
    private volatile string sensorStatus="Ready for diagnostics";
    internal void SetupSensors()
    {
        // Both launch and close are serialized by the desktop dispatcher.
        if(sensorWorker==null || !setup.IsCompleted || stop.IsCancellationRequested)return;
        var area=$"Performance · Sensor setup · request {Interlocked.Increment(ref setupRequest)}";
        var queued=Stopwatch.GetTimestamp();
        sensorStatus="Checking bundled installer";
        setup=Task.Run(async ()=>{
            var clock=Stopwatch.StartNew();
            var wait=Stopwatch.GetElapsedTime(queued).TotalMilliseconds;
            DesktopTrace.Known("DEBUG",area,"Attempt 1. Starting PerformanceSensors.ps1 for CPU sensor setup.");
            DesktopTrace.Known("CONTEXT",area,"CPU sensor setup requested. ECC will check the bundled installer before asking for permission.");
            bool started=false;
            try{
                var info=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe")){
                    UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,
                    StandardOutputEncoding=System.Text.Encoding.UTF8,WorkingDirectory=Environment.SystemDirectory
                };
                foreach(var arg in new[]{"-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",sensorWorker})info.ArgumentList.Add(arg);
                using var process=Process.Start(info)??throw new InvalidOperationException();
                started=true;
                var drain=process.StandardError.BaseStream.CopyToAsync(Stream.Null);
                string? outcome=null;
                while(await process.StandardOutput.ReadLineAsync() is string line){
                    if(line.StartsWith("STEP ")){
                        sensorStatus=line[5..] switch {
                            "Checking CPU sensor installer integrity"=>"Checking CPU sensor installer integrity",
                            "Checking CPU sensor installer signature"=>"Checking CPU sensor installer signature",
                            "Requesting permission to install CPU sensor driver"=>"Requesting permission to install CPU sensor driver",
                            "Installing CPU sensor driver; waiting for the installer to exit"=>"Installing CPU sensor driver. Waiting for the installer to exit.",
                            _=>"Waiting for CPU sensor setup."
                        };
                        DesktopTrace.Known("DEBUG",area,sensorStatus);
                    }else if(line.StartsWith("DONE ")||line.StartsWith("ERROR "))outcome=line;
                }
                await process.WaitForExitAsync();
                await drain;
                // Require a known terminal reply and exit status. Never replay an
                // installation after an unconfirmed outcome or copy its output.
                sensorStatus=(process.ExitCode,outcome) switch {
                    (0,"DONE CPU sensor installer finished. ECC will retry its temperature provider automatically. Exit 0.")=>"CPU sensor installer finished. ECC will retry its temperature provider automatically.",
                    (0,"DONE CPU sensor installer finished; Windows restart is required. Exit 3010.")=>"CPU sensor installer finished. Windows restart is required.",
                    (1,"ERROR Elevation declined.")=>"CPU sensor setup cancelled. Windows permission was declined. Open Performance and start setup again only if you want to approve it.",
                    (1,"ERROR The bundled installer failed its integrity check.")=>"PawnIO_setup.exe failed its integrity check. Setup stopped before launch. Restore the matching ECC package and reopen Performance to check setup.",
                    (1,"ERROR The sensor driver installer signature could not be verified.")=>"Windows could not verify the signature of PawnIO_setup.exe. Setup stopped before launch. Verify the matching ECC package before reopening Performance.",
                    _=>"PerformanceSensors.ps1 did not confirm installation. Open Performance and check CPU sensor status before retrying."
                };
                if(sensorStatus.StartsWith("CPU sensor installer finished."))DesktopTrace.Known("CONTEXT",area,sensorStatus);
                else DesktopTrace.MonitorError(area,sensorStatus);
            }catch(Exception){
                sensorStatus=started?"PerformanceSensors.ps1 lost contact. Check CPU sensor status in Performance before repeating setup.":
                    "Could not start PerformanceSensors.ps1. Check Windows PowerShell and script permissions, then reopen Performance.";
                DesktopTrace.MonitorError(area,sensorStatus);
            }
            finally{DesktopTrace.Known("PERF",area,$"CPU sensor setup queued {wait:F1} ms, worker {clock.Elapsed.TotalMilliseconds:F1} ms, no retries. Total",Stopwatch.GetElapsedTime(queued).TotalMilliseconds);}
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
            string? incident=null;
            while(!token.IsCancellationRequested){
                if(!DesktopPreferences.MonitorAi){
                    Volatile.Write(ref ai,null);
                    await Task.Delay(1000,token).ConfigureAwait(false);
                    continue;
                }
                var timer=Stopwatch.StartNew();
                try{
                    Volatile.Write(ref ai,await monitor.SampleAsync(token).ConfigureAwait(false));
                    if(incident!=null){DesktopTrace.SampleRecovered(true,incident);incident=null;}
                    if(count++%10==0)DesktopTrace.Log("PERF","Performance","Local AI status check completed",timer.Elapsed.TotalMilliseconds);
                }catch(Exception ex) when(!token.IsCancellationRequested){
                    Volatile.Write(ref ai,null);
                    incident=DesktopTrace.SampleFailure(true,ex,timer.Elapsed.TotalMilliseconds,incident);
                }
                await Task.Delay(3000,token).ConfigureAwait(false);
            }
        }catch(OperationCanceledException) when(token.IsCancellationRequested){}
        catch(Exception ex){Failure("AI sampler",ex);}
    }
    void Collect(string root, Action<string> publish,CancellationToken token)
    {
        var eccDrive=Path.GetPathRoot(root)?.TrimEnd('\\').ToUpperInvariant();
        int count=0;
        string? incident=null;
        double max=0;
        while(!token.IsCancellationRequested){
            var sampleStart=Stopwatch.GetTimestamp();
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
                    max=Math.Max(max,timer.Elapsed.TotalMilliseconds);
                    if(DesktopPreferences.Verbose)DesktopTrace.Log("DEBUG","Performance","Sample collected on the dedicated hardware worker",timer.Elapsed.TotalMilliseconds);
                    if(++count==1 || count%60==0){
                        DesktopTrace.Log("PERF","Performance",$"Delivered {count} host samples since startup. Slowest collection this interval",max);
                        max=0;
                    }
                    if(incident!=null){DesktopTrace.SampleRecovered(false,incident);incident=null;}
                    if(token.WaitHandle.WaitOne((int)Math.Max(50,500-timer.ElapsedMilliseconds)))break;
                    sampleStart=Stopwatch.GetTimestamp();
                }
            }catch(Exception ex){
                if(token.IsCancellationRequested)break;
                incident=DesktopTrace.SampleFailure(false,ex,Stopwatch.GetElapsedTime(sampleStart).TotalMilliseconds,incident);
                if(token.WaitHandle.WaitOne(3000))break;
            }
        }
    }
    internal async Task<bool> CloseAsync()
    {
        int priorFailures=recorder.FailedStops;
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
        bool timedOut=await Task.WhenAny(drain,Task.Delay(2000))!=drain;
        // The recorder reports failed final writes through FailedStops even
        // when its task completed normally. Neither case confirms the tail.
        bool recorded=recording.IsCompletedSuccessfully && recorder.FailedStops==priorFailures;
        if(timedOut){
            if(!recorded)DesktopTrace.Log("ERROR","Performance","Recording did not finish before the shutdown deadline.");
            if(!hostLoop.IsCompleted||!aiLoop.IsCompleted)DesktopTrace.Log("WARN","Performance","A background sampler was still stopping when the desktop closed.");
        }
        DesktopTrace.Log("PERF","Performance","Recording and sampler shutdown wait",timer.Elapsed.TotalMilliseconds);
        return recorded;
    }
}
