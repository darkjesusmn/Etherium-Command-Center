using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using Microsoft.Win32.SafeHandles;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace Ecc {
    public static class HytaleTransfers {
        // Same bounded native decision allowlist as PowerShell workers; never pass payload text.
        public static void Trace(object operation,string decision,long count=1) {
            if(operation==null)return;
            try{var method=operation.GetType().GetMethod("TraceDecision",new[]{typeof(string),typeof(long)});if(method!=null)method.Invoke(operation,new object[]{decision,count});}catch{}
        }
        // Reflection avoids a second compiled dependency on PowerShell's in-memory Operations assembly.
        public static void Report(object operation,string stage,long completed=-1,long total=0) {
            if(operation==null)return;
            try{operation.GetType().GetMethod("Report",new[]{typeof(string),typeof(long),typeof(long)}).Invoke(operation,new object[]{stage,completed,total});}
            catch(TargetInvocationException ex){ExceptionDispatchInfo.Capture(ex.InnerException).Throw();}
        }
        public static void Check(object operation) {
            if(operation==null)return;
            try{operation.GetType().GetMethod("ThrowIfCancellationRequested").Invoke(operation,null);}
            catch(TargetInvocationException ex){throw ex.InnerException;}
        }
        public static string Child(string root,string relative) {
            if(String.IsNullOrWhiteSpace(relative)||Path.IsPathRooted(relative)||relative.IndexOf(':')>=0)throw new IOException("Invalid relative file path: "+relative);
            string prefix=Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;
            string result=Path.GetFullPath(Path.Combine(prefix,relative.Replace('/',Path.DirectorySeparatorChar)));
            if(!result.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))throw new IOException("File path escapes its intended folder: "+relative);
            // A junction in the destination must not redirect package/mod writes outside this root.
            string parent=Path.GetDirectoryName(result);
            while(parent!=null && parent.StartsWith(prefix,StringComparison.OrdinalIgnoreCase)){
                if(Directory.Exists(parent)&&(File.GetAttributes(parent)&FileAttributes.ReparsePoint)!=0)throw new IOException("Destination traverses a reparse point: "+parent);
                parent=Path.GetDirectoryName(parent);
            }
            if((File.Exists(result)||Directory.Exists(result))&&(File.GetAttributes(result)&FileAttributes.ReparsePoint)!=0)throw new IOException("Destination is a reparse point: "+result);
            return result;
        }
        // Cleanup deliberately ignores cancellation: ownership ends only after confirmed exit.
        // Delegates keep the refusal/retry contract independently testable without killing real processes.
        static void ConfirmOwnedExit(Func<bool> hasExited,Action kill,Func<int,bool> wait,object operation) {
            bool attempted=false,pending=false;
            while(true){
                try{if(hasExited()){if(attempted)Trace(operation,"hytale-process-kill-confirmed");return;}}catch{}
                if(!attempted){attempted=true;Trace(operation,"hytale-process-kill-attempt");}
                try{kill();if(wait(250)){Trace(operation,"hytale-process-kill-confirmed");return;}}catch{}
                if(!pending){pending=true;Trace(operation,"hytale-process-cleanup-unconfirmed");try{Report(operation,"Waiting to release owned Hytale downloader");}catch{}}
                Thread.Sleep(250);
            }
        }
        // Scalar observations only: no removed text, auth material or queue/buffer
        // ownership survives this receipt. Stage counts must not be summed as
        // unique lost lines (one line may be affected at several boundaries).
        public sealed class OutputCaptureHealth {
            readonly object gate=new object();
            readonly bool auth;
            readonly long[] lines=new long[2],truncated=new long[2],removed=new long[2],omitted=new long[2],omittedChars=new long[2],retained=new long[2];
            readonly bool[] ended=new bool[2];
            long ingressEvicted,downstreamEvicted,drained,reportReturns,reportFailures,discarded;
            public OutputCaptureHealth(bool authentication){auth=authentication;}
            public string Observe(bool error,string raw){
                int i=error?1:0;
                lock(gate){
                    if(raw==null){ended[i]=true;return null;}
                    lines[i]++;
                    if(raw.Length>4096){truncated[i]++;removed[i]+=raw.Length-4096;}
                }
                return Limit(raw);
            }
            public void Append(bool error,StringBuilder buffer,string line){
                int i=error?1:0;
                // Preserve the existing threshold-plus-one-bounded-line policy.
                // Counts describe that policy rather than silently changing it.
                lock(gate){
                    if(buffer.Length<1048576){buffer.AppendLine(line);retained[i]=buffer.Length;}
                    else{omitted[i]++;omittedChars[i]+=line.Length+Environment.NewLine.Length;}
                }
            }
            public void Enqueue(ConcurrentQueue<string> queue,string line,bool downstream){
                long drops=BoundedEnqueue(queue,line);
                lock(gate){if(downstream)downstreamEvicted+=drops;else ingressEvicted+=drops;}
            }
            public void Dequeued(){lock(gate){drained++;}}
            public void ReportReturned(){lock(gate){reportReturns++;}}
            public void ReportFailed(){lock(gate){reportFailures++;}}
            public void Discarded(){lock(gate){discarded++;}}
            public Hashtable Snapshot(int remaining,string outcome){
                lock(gate){
                    bool partial=ingressEvicted+downstreamEvicted+truncated[0]+truncated[1]+omitted[0]+omitted[1]+reportFailures+discarded+remaining>0;
                    string coverage=partial?"partial":(!ended[0]||!ended[1]||outcome!="completed")?"unknown":"observed_complete";
                    return new Hashtable{{"captureId",id},{"outcome",outcome},{"authenticationCapture",auth},{"textCaptureRequested",!auth},
                        {"stdoutLines",lines[0]},{"stderrLines",lines[1]},{"stdoutTruncatedLines",truncated[0]},{"stderrTruncatedLines",truncated[1]},
                        {"stdoutTruncatedChars",removed[0]},{"stderrTruncatedChars",removed[1]},
                        {"stdoutBufferOmittedLines",omitted[0]},{"stderrBufferOmittedLines",omitted[1]},
                        {"stdoutBufferOmittedChars",omittedChars[0]},{"stderrBufferOmittedChars",omittedChars[1]},
                        {"stdoutRetainedChars",retained[0]},{"stderrRetainedChars",retained[1]},
                        {"ingressEvictedLines",ingressEvicted},{"downstreamEvictedLines",downstreamEvicted},
                        {"drainedLines",drained},{"reportCallReturns",reportReturns},{"reportCallFailures",reportFailures},
                        {"finalDiscardedLines",discarded},{"remainingLines",(long)remaining},{"stdoutEnded",ended[0]},{"stderrEnded",ended[1]},
                        {"coverage",coverage},{"downstreamAttribution","shared_queue_evictions"},{"deliveryVerified",false}};
                }
            }
            readonly string id=Guid.NewGuid().ToString("N");
        }
        static void PublishCapture(Hashtable receipt){
            // Diagnostics is an optional separately compiled owner. Its method
            // validates the scalar schema and independently gates explicit REC.
            try{foreach(var assembly in AppDomain.CurrentDomain.GetAssemblies()){
                var type=assembly.GetType("Ecc.Diagnostics",false);
                if(type==null)continue;var method=type.GetMethod("HytaleCaptureHealth");
                if(method!=null)method.Invoke(null,new object[]{receipt});break;
            }}catch{}
        }
        // Keep the downloader's scratch files alongside its ECC-owned work or state.
        // Do not change the parent environment or the game server process.
        static void SetDownloaderTemp(ProcessStartInfo info){
            var path=Path.GetFullPath(info.WorkingDirectory);
            CheckWork(path);
            info.WorkingDirectory=path;
            info.EnvironmentVariables["TEMP"]=path;
            info.EnvironmentVariables["TMP"]=path;
            info.EnvironmentVariables["TMPDIR"]=path;
        }
        public static Hashtable Run(string executable,string arguments,string directory,int seconds,object operation,ConcurrentQueue<string> logs) {
            arguments=(arguments??"").Trim().ToLowerInvariant();
            if(arguments!="-version" && arguments!="-check-update")
                throw new IOException("Use the managed version checks. Install server updates manually with the vendor installer.");
            Trace(operation,"hytale-process-run-start");
            var queue=new ConcurrentQueue<string>();var stdout=new StringBuilder();var stderr=new StringBuilder();var guard=new object();
            var health=new OutputCaptureHealth(false);string outcome="failed";Exception primary=null;Hashtable result=null;
            using(var process=new Process()){
                process.StartInfo=new ProcessStartInfo(executable,arguments??""){WorkingDirectory=directory,UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true,CreateNoWindow=true};
                SetDownloaderTemp(process.StartInfo);
                DataReceivedEventHandler output=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(false,e.Data);if(line==null)return;health.Enqueue(queue,line,false);lock(guard){health.Append(false,stdout,line);}};
                DataReceivedEventHandler error=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(true,e.Data);if(line==null)return;health.Enqueue(queue,"[stderr] "+line,false);lock(guard){health.Append(true,stderr,line);}};
                process.OutputDataReceived+=output;process.ErrorDataReceived+=error;
                var clock=Stopwatch.StartNew();
                bool started=false;
                try{
                    Report(operation,"Starting Hytale downloader");
                    process.Start();started=true;Trace(operation,"hytale-process-started");process.BeginOutputReadLine();process.BeginErrorReadLine();
                    while(!process.WaitForExit(50)){
                        Check(operation);Drain(queue,operation,logs,health);
                        if(clock.Elapsed.TotalSeconds>seconds)throw new TimeoutException("Hytale downloader timed out. Check authorization and network access.");
                    }
                    process.WaitForExit();Drain(queue,operation,logs,health);
                    Trace(operation,process.ExitCode==0?"hytale-process-exit-zero":"hytale-process-exit-nonzero");
                    outcome="completed";result=new Hashtable{{"ExitCode",process.ExitCode},{"Output",stdout.ToString()},{"ErrorOutput",stderr.ToString()}};return result;
                }catch(Exception failure){
                    primary=failure;outcome=failure is OperationCanceledException?"cancelled":failure is TimeoutException?"timeout":"failed";
                    Trace(operation,failure is OperationCanceledException?"hytale-process-cancelled":failure is TimeoutException?"hytale-process-timeout":"hytale-process-failed");
                    if(started)ConfirmOwnedExit(delegate{return process.HasExited;},delegate{process.Kill();},delegate(int ms){return process.WaitForExit(ms);},operation);
                    throw;
                }
                finally{process.OutputDataReceived-=output;process.ErrorDataReceived-=error;
                    try{var receipt=health.Snapshot(queue.Count,outcome);if(result!=null)result["CaptureHealth"]=receipt;
                    if(primary!=null){try{primary.Data["Ecc.HytaleCaptureHealth"]=receipt;primary.GetBaseException().Data["Ecc.HytaleCaptureHealth"]=receipt;}catch{}}
                    PublishCapture(receipt);}catch{}
                    Trace(operation,"hytale-process-handlers-detached");Trace(operation,"hytale-process-ms",clock.ElapsedMilliseconds);}
            }
        }
        static void Drain(ConcurrentQueue<string> queue,object operation,ConcurrentQueue<string> logs,OutputCaptureHealth health){
            string line;int count=0;while(count++<4096 && queue.TryDequeue(out line)){
                health.Dequeued();if(logs!=null)health.Enqueue(logs,line,true);
                try{Report(operation,line);if(operation!=null)health.ReportReturned();}
                catch{health.ReportFailed();throw;}
            }
        }
        // Authentication output never enters normal logs or operation result diagnostics.
        // Only an allowlisted device URL and the version are extracted from raw output.
        public static Hashtable RunAuthentication(string executable,string directory,int seconds,object operation,IDictionary prompt) {
            return RunDeviceCommand(executable,"-print-version -skip-update-check",directory,seconds,operation,prompt);
        }
        public static Hashtable RunDeviceCommand(string executable,string arguments,string directory,int seconds,object operation,IDictionary prompt) {
            arguments=(arguments??"").Trim().ToLowerInvariant();
            if(arguments!="-print-version" && arguments!="-print-version -skip-update-check")
                throw new IOException("Use the managed login or version check. Install server updates manually with the vendor installer.");
            string failureKind="exit";
            Trace(operation,"hytale-process-auth-start");
            var queue=new ConcurrentQueue<string>();
            var health=new OutputCaptureHealth(true);string outcome="failed";Exception primary=null;Hashtable result=null;
            string version=null;bool urlObserved=false,codeObserved=false,versionObserved=false,loginConfirmed=false;
            using(var process=new Process()){
                process.StartInfo=new ProcessStartInfo(executable,arguments){WorkingDirectory=directory,UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true,CreateNoWindow=true};
                SetDownloaderTemp(process.StartInfo);
                DataReceivedEventHandler receive=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(false,e.Data);if(line!=null)health.Enqueue(queue,line,false);};
                DataReceivedEventHandler receiveError=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(true,e.Data);if(line!=null)health.Enqueue(queue,line,false);};
                process.OutputDataReceived+=receive;process.ErrorDataReceived+=receiveError;
                var clock=Stopwatch.StartNew();
                bool started=false;
                try{
                    Report(operation,arguments=="-print-version"?"Checking server version":"Checking downloader login");
                    process.Start();started=true;Trace(operation,"hytale-process-started");process.BeginOutputReadLine();process.BeginErrorReadLine();
                    bool exited=false;
                    do{
                        exited=process.WaitForExit(50);Check(operation);
                        if(exited)process.WaitForExit();
                        string line;
                        while(queue.TryDequeue(out line)){
                            health.Dequeued();
                            if(failureKind=="refresh" || System.Text.RegularExpressions.Regex.IsMatch(line,@"(?i)invalid_grant|invalid refresh token|refresh token (?:is )?(?:invalid|expired|revoked)"))failureKind="refresh";
                            else if(System.Text.RegularExpressions.Regex.IsMatch(line,@"(?i)unauthorized|access_denied|expired_token|authentication failed|\b40[13]\b"))failureKind="authentication";
                            else if(System.Text.RegularExpressions.Regex.IsMatch(line,@"(?i)timeout|timed out|connection refused|no such host|certificate|dial tcp"))failureKind="network";
                            else if(System.Text.RegularExpressions.Regex.IsMatch(line,@"(?i)permission denied|access is denied|no space left|disk full"))failureKind="storage";
                            // Never accept an official-looking prefix of a longer URL.
                            var match=System.Text.RegularExpressions.Regex.Match(line,@"(?:^|[\s(<])(?<link>https://(?:accounts\.hytale\.com/device|oauth\.accounts\.hytale\.com/oauth2/device/verify)(?:\?user_code=[A-Za-z0-9-]{4,32})?)(?=$|[\s)>])");
                            if(match.Success && prompt!=null){lock(prompt.SyncRoot){prompt["Url"]=match.Groups["link"].Value;}if(!urlObserved){urlObserved=true;Trace(operation,"hytale-auth-url-observed");}}
                            var code=System.Text.RegularExpressions.Regex.Match(line,@"(?i)\b(?:(?:enter|authorization|user|device)\s+(?:the\s+)?)?code\s*:\s*([A-Z0-9-]{4,32})\b");
                            if(code.Success && prompt!=null){lock(prompt.SyncRoot){prompt["Code"]=code.Groups[1].Value;}if(!codeObserved){codeObserved=true;Trace(operation,"hytale-auth-code-observed");}}
                            // A generic percentage or a browser launch is not an approval.
                            if(urlObserved && !loginConfirmed && System.Text.RegularExpressions.Regex.IsMatch(line,@"(?i)^\s*(?:\[[^\]]{1,48}\]\s*)*(?:successfully authenticated|authenticated successfully|authentication successful|device authorization successful|login successful)(?:[.!]|\s|$)")){
                                loginConfirmed=true;
                                Report(operation,"Downloader login confirmed");
                            }
                            var v=System.Text.RegularExpressions.Regex.Match(line,@"^\s*(?:Version:\s*)?(\d{4}\.\d{2}\.\d{2}-[A-Za-z0-9._-]+|\d+\.\d+\.\d+(?:[-+][A-Za-z0-9._-]+)?)\s*$");
                            if(v.Success){version=v.Groups[1].Value;if(!versionObserved){versionObserved=true;Trace(operation,"hytale-auth-version-observed");}}
                        }
                        if(clock.Elapsed.TotalSeconds>seconds)throw new TimeoutException("Downloader authorization timed out; retry to obtain a new device code.");
                    }while(!exited);
                    Trace(operation,process.ExitCode==0?"hytale-process-exit-zero":"hytale-process-exit-nonzero");
                    if(process.ExitCode==0 && version!=null && urlObserved && !loginConfirmed)Report(operation,"Downloader login confirmed");
                    outcome="completed";result=new Hashtable{{"ExitCode",process.ExitCode},{"Version",version},{"FailureKind",failureKind}};return result;
                }catch(Exception failure){
                    primary=failure;outcome=failure is OperationCanceledException?"cancelled":failure is TimeoutException?"timeout":"failed";
                    Trace(operation,failure is OperationCanceledException?"hytale-process-cancelled":failure is TimeoutException?"hytale-process-timeout":"hytale-process-failed");
                    if(started)ConfirmOwnedExit(delegate{return process.HasExited;},delegate{process.Kill();},delegate(int ms){return process.WaitForExit(ms);},operation);
                    throw;
                }finally{process.OutputDataReceived-=receive;process.ErrorDataReceived-=receiveError;
                    string discarded;while(queue.TryDequeue(out discarded)){health.Discarded();}
                    try{var receipt=health.Snapshot(queue.Count,outcome);if(result!=null)result["CaptureHealth"]=receipt;
                    if(primary!=null){try{primary.Data["Ecc.HytaleCaptureHealth"]=receipt;primary.GetBaseException().Data["Ecc.HytaleCaptureHealth"]=receipt;}catch{}}
                    PublishCapture(receipt);}catch{}
                    Trace(operation,"hytale-process-handlers-detached");Trace(operation,"hytale-process-ms",clock.ElapsedMilliseconds);}
            }
        }
        static string Limit(string line){return line.Length>4096?line.Substring(0,4096)+" [line truncated]":line;}
        static long BoundedEnqueue(ConcurrentQueue<string> queue,string line){long dropped=0;queue.Enqueue(line);string discard;while(queue.Count>4096){if(queue.TryDequeue(out discard))dropped++;}return dropped;}
        static void Wait(Task task,int seconds,object operation,string stage,ref Task outstanding){
            outstanding=task;
            var clock=Stopwatch.StartNew();bool failure=false;
            try{while(!task.IsCompleted){Check(operation);if(clock.Elapsed.TotalSeconds>seconds)throw new TimeoutException(stage+" timed out.");Thread.Sleep(25);}
                outstanding=null; // GetResult now owns any exception and error response.
                task.GetAwaiter().GetResult();}
            catch(OperationCanceledException){failure=true;Trace(operation,"hytale-wait-cancelled");throw;}
            catch(TimeoutException){failure=true;Trace(operation,"hytale-wait-timeout");throw;}
            catch{failure=true;Trace(operation,"hytale-wait-failed");throw;}
            finally{if(failure||clock.ElapsedMilliseconds>=1000){Trace(operation,stage=="Reading download"?"hytale-wait-read":"hytale-wait-connect");if(!failure)Trace(operation,"hytale-wait-slow");Trace(operation,"hytale-wait-ms",clock.ElapsedMilliseconds);}}
        }
        // Abort returning does not settle an outstanding request. Observe its
        // eventual fault or release a late reply without retaining the operation,
        // touching the destination again or waiting on the caller's thread.
        static void ObserveLateDownload(Task task,Hashtable outcome){
            var late=Hashtable.Synchronized(new Hashtable{
                {"Stage",task is Task<WebResponse>?"connect":"read"},
                {"Status","pending"},{"Response","not_acquired"}});
            outcome["Late"]=late;
            try{
                task.ContinueWith(completed=>{
                    WebResponse reply=null;string status="returned";
                    try{
                        var request=completed as Task<WebResponse>;
                        if(request!=null)reply=request.GetAwaiter().GetResult();
                        else completed.GetAwaiter().GetResult();
                    }catch(Exception error){
                        status=completed.IsCanceled?"cancelled":"faulted";
                        var web=error as WebException;
                        // A late read belongs to the response already released
                        // by ReceiveDownload. Only a connect can supply a new one.
                        if(web!=null && completed is Task<WebResponse>)reply=web.Response;
                    }
                    if(reply!=null){
                        try{reply.Dispose();late["Response"]="returned";}
                        catch{late["Response"]="threw";}
                    }
                    late["Status"]=status;
                },CancellationToken.None,TaskContinuationOptions.None,TaskScheduler.Default);
            }catch{late["Status"]="unconfirmed";}
        }
        static void ReleaseDownload(IDisposable resource,string phase,Hashtable outcome,Hashtable faults) {
            if(resource==null)return;
            try{resource.Dispose();outcome[phase]="returned";}
            catch(Exception error){outcome[phase]="threw";faults[phase]=error;}
        }
        // The transport owns a partial file only after CreateNew returns.
        // Never infer absence from File.Exists, or retry an uncertain delete.
        internal static long ReceiveDownload(Func<Task<WebResponse>> start,Action abort,Func<string,Stream> create,
            Action<string> delete,string destination,object operation,int timeoutSeconds) {
            var outcome=new Hashtable {
                {"Id",Guid.NewGuid().ToString("N")},{"Primary","pending"},{"Abort","not_attempted"},
                {"Partial","not_created"},{"Output","not_acquired"},{"Input","not_acquired"},{"Response","not_acquired"}
            };
            var faults=new Hashtable();
            WebResponse response=null;Stream input=null,output=null;
            Exception primary=null;long received=0;Task outstanding=null;
            try{
                var responseTask=start();Wait(responseTask,timeoutSeconds,operation,"Connecting to download service",ref outstanding);
                response=responseTask.Result;Trace(operation,"hytale-download-response");
                var finalUri=response.ResponseUri;if(finalUri.Scheme!="https"&&!finalUri.IsLoopback)throw new IOException("Download redirected away from HTTPS.");
                long total=response.ContentLength;
                input=response.GetResponseStream();output=create(destination);
                outcome["Partial"]="created";
                byte[] buffer=new byte[131072];
                while(true){
                    Check(operation);
                    var read=input.ReadAsync(buffer,0,buffer.Length);Wait(read,timeoutSeconds,operation,"Reading download",ref outstanding);
                    int count=read.Result;if(count==0)break;
                    output.Write(buffer,0,count);received+=count;Report(operation,"Downloading "+Path.GetFileName(destination),received,total);
                }
                if(total>=0&&received!=total)throw new IOException("Download length does not match the server response.");
                if(received==0)throw new IOException("Download is empty.");
                outcome["Primary"]="received";
            }catch(Exception error){
                primary=error;
                var web=error as WebException;
                if(response==null && web!=null)response=web.Response;
                outcome["Primary"]=error is OperationCanceledException?"cancelled":
                    error is TimeoutException || (web!=null && web.Status==WebExceptionStatus.Timeout)?"timeout":
                    web!=null?"network":error is IOException?"io":"failed";
            }finally{
                ReleaseDownload(output,"Output",outcome,faults);
                ReleaseDownload(input,"Input",outcome,faults);
                ReleaseDownload(response,"Response",outcome,faults);
            }
            if(primary==null && faults.Count==0){
                Trace(operation,"hytale-download-bytes",received);Trace(operation,"hytale-download-success");return received;
            }
            if(primary==null)primary=new IOException("Download returned but resource cleanup failed. Inspect before retrying.");
            try{abort();outcome["Abort"]="returned";}
            catch(Exception error){faults["Abort"]=error;outcome["Abort"]="threw";Trace(operation,"hytale-download-abort-failed");}
            if(outstanding!=null)ObserveLateDownload(outstanding,outcome);
            if(output!=null){
                try{delete(destination);outcome["Partial"]="delete_returned";Trace(operation,"hytale-download-partial-removed");}
                catch(Exception error){faults["Delete"]=error;outcome["Partial"]="delete_unconfirmed";Trace(operation,"hytale-download-partial-unconfirmed");}
            }
            outcome["CleanupFailures"]=faults.Count;outcome["BytesWritten"]=received;
            if(faults.Count>0)Trace(operation,"hytale-download-cleanup-failed",faults.Count);
            try{primary.Data["Ecc.HytaleDownloadOutcome"]=outcome;primary.Data["Ecc.HytaleDownloadCleanup"]=faults;}catch{}
            ExceptionDispatchInfo.Capture(primary).Throw();
            throw primary;
        }
        public static long Download(string url,string destination,IDictionary headers,object operation,int timeoutSeconds=60){
            var diagnosticClock=Stopwatch.StartNew();Trace(operation,"hytale-download-start");
            try{
            CheckDownloadPath(destination);Check(operation);
            var uri=new Uri(url);if(uri.Scheme!="https" && !(uri.Scheme=="http"&&uri.IsLoopback))throw new IOException("Downloads require HTTPS.");
            var request=(HttpWebRequest)WebRequest.Create(uri);request.AllowAutoRedirect=true;request.UserAgent="EtheriumCommandCenter/0.9";request.ReadWriteTimeout=timeoutSeconds*1000;
            if(headers!=null)foreach(DictionaryEntry entry in headers){if((string)entry.Key=="Accept")request.Accept=Convert.ToString(entry.Value);else request.Headers[(string)entry.Key]=Convert.ToString(entry.Value);}
            return ReceiveDownload(request.GetResponseAsync,request.Abort,
                path=>{CheckDownloadPath(path);return new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);},
                path=>{CheckDownloadPath(path);File.Delete(path);},destination,operation,timeoutSeconds);
            }catch(OperationCanceledException){Trace(operation,"hytale-download-cancelled");throw;}
            catch(Exception error){
                try{
                    Exception cause=error;while(cause.InnerException!=null && !(cause is WebException))cause=cause.InnerException;
                    var web=cause as WebException;
                    if(web!=null){
                        Trace(operation,"hytale-http-failed");
                        var response=web.Response as HttpWebResponse;if(response!=null)Trace(operation,"hytale-http-status",(long)response.StatusCode);
                        Trace(operation,web.Status==WebExceptionStatus.Timeout?"hytale-http-timeout":web.Status==WebExceptionStatus.NameResolutionFailure?"hytale-http-dns-failed":web.Status==WebExceptionStatus.ConnectFailure?"hytale-http-connect-failed":web.Status==WebExceptionStatus.TrustFailure || web.Status==WebExceptionStatus.SecureChannelFailure?"hytale-http-tls-failed":"hytale-http-response-failed");
                    }else if(cause is TimeoutException){Trace(operation,"hytale-http-timeout");}
                    else if(cause is IOException){Trace(operation,"hytale-download-io-failed");}
                }catch{} // Preserve the original transfer failure.
                Trace(operation,"hytale-download-failed");throw;
            }
            finally{Trace(operation,"hytale-download-ms",diagnosticClock.ElapsedMilliseconds);}
        }
        public static void ValidateZip(string path){using(var zip=ZipFile.OpenRead(path)){if(zip.Entries.Count==0)throw new IOException("Archive is empty: "+Path.GetFileName(path));}}
        public static void ValidateMod(string path){
            RegularParents(path);
            using(var zip=ZipFile.OpenRead(path)){
                ValidateEntries(zip,Path.GetDirectoryName(path));
                var manifest=zip.GetEntry("manifest.json");
                if(manifest==null||manifest.Length==0||manifest.Length>1048576)
                    throw new IOException("Choose a Hytale mod JAR containing its root manifest.json.");
            }
        }
        static void ValidateEntries(ZipArchive zip,string destination){
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var entry in zip.Entries){
                string name=entry.FullName.Replace('\\','/');if(name.StartsWith("/")||name.Split('/').Length==0)throw new IOException("Archive contains an absolute path.");
                foreach(string part in name.TrimEnd('/').Split('/'))
                    if(part.Length==0||part.EndsWith(".")||part.EndsWith(" ")||part.IndexOfAny(Path.GetInvalidFileNameChars())>=0||
                       System.Text.RegularExpressions.Regex.IsMatch(part,@"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)",System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                        throw new IOException("Archive contains path traversal or an invalid name.");
                Child(destination,name);if(((entry.ExternalAttributes>>16)&0xF000)==0xA000)throw new IOException("Archive contains a symbolic link.");
                if(!names.Add(name.TrimEnd('/')))throw new IOException("Archive contains duplicate destination paths: "+name);
            }
        }
        public static string[] Stage(string zipPath,string destination,bool server,object operation){
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="failed";
            var diagnosticClock=Stopwatch.StartNew();Trace(operation,"hytale-stage-start");
            try{
            if(server)throw new IOException("Install Hytale server files manually with the vendor installer, then refresh.");
            string work=Path.GetDirectoryName(destination);
            CheckWork(work);
            if(destination!=Child(work,"stage") || zipPath!=Child(work,"downloader.zip"))
                throw new IOException("Extract only the downloaded tool in its own ECC staging directory.");
            Check(operation);
            var staged=new List<string>();
            using(var zip=ZipFile.OpenRead(zipPath)){
                ValidateEntries(zip,destination);long total=zip.Entries.Count;long index=0;
                Trace(operation,"hytale-stage-entries-validated",total);
                foreach(var entry in zip.Entries){Check(operation);index++;Report(operation,"Extracting verified package",index,total);if(entry.FullName.EndsWith("/")||entry.FullName.EndsWith("\\"))continue;
                    string name=entry.FullName.Replace('\\','/');
                    if(!Path.GetFileName(name).Equals("hytale-downloader-windows-amd64.exe",StringComparison.OrdinalIgnoreCase))continue;
                    Check(operation);RegularParents(destination);
                    string path=Child(destination,name);Directory.CreateDirectory(Path.GetDirectoryName(path));using(var input=entry.Open())using(var output=new FileStream(path,FileMode.CreateNew)){input.CopyTo(output);}
                    staged.Add(name);
                }
            }
            Trace(operation,"hytale-stage-files",staged.Count);Trace(operation,"hytale-stage-success");
            var files=staged.ToArray();outcome="completed";return files;
            }catch(OperationCanceledException){outcome="cancelled";Trace(operation,"hytale-stage-cancelled");throw;}
            catch{Trace(operation,"hytale-stage-failed");throw;}
            finally {
                Trace(operation,"hytale-stage-ms",diagnosticClock.ElapsedMilliseconds);
                try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("HytaleTransfers.cs","Extract the Hytale package into a staging folder before installation",
                        "The package could not be staged. Check the archive, free space and write access, then retry with an empty staging folder.",started,outcome);
                } catch { }
            }
        }
        public static bool Persistent(string relative){
            string first=relative.Replace('\\','/').Split('/')[0].ToLowerInvariant();
            return first.StartsWith(".",StringComparison.Ordinal)||first=="installed.json"||new HashSet<string>{"universe","worlds","mods","mods_disabled","logs","backup","backups","config","configs","config.json","permissions.json","whitelist.json","bans.json","auth.json","credentials.json","cf_mod_metadata.json","mod_notes.json"}.Contains(first);
        }
        static Hashtable PersistenceOutcome(string kind){return new Hashtable{
            {"Id",Guid.NewGuid().ToString("N")},{"Kind",kind},{"StartedUtc",DateTime.UtcNow},{"EndedUtc",null},{"ElapsedMs",null},
            {"Phase","preparation"},{"Outcome","running"},{"BackupAttempts",0},{"BackupReturns",0},{"CommitAttempts",0},{"CommitReturns",0},
            {"CleanupAttempts",0},{"CleanupReturns",0},{"CleanupFailures",0},{"Temporary","not_created"},
            {"RollbackAttempts",0},{"RollbackReturns",0},{"RollbackFailures",0},{"RollbackUnobserved",0},{"UnconfirmedCommits",0},{"Rollback","not_requested"}
        };}
        static void PersistenceIncrement(Hashtable outcome,string key){outcome[key]=(int)outcome[key]+1;}
        static void RegularParents(string path) {
            for(string dir=Path.GetFullPath(path);dir!=null;dir=Path.GetDirectoryName(dir)){
                try{if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0)throw new IOException("Hytale paths must not use links.");}
                catch(FileNotFoundException){}catch(DirectoryNotFoundException){}
            }
        }
        static string LocalPath(string path) {
            if(String.IsNullOrWhiteSpace(path)||!System.Text.RegularExpressions.Regex.IsMatch(path,@"\A[A-Za-z]:[\\/]")||
               path.IndexOf(':',2)>=0)
                throw new IOException("Select an absolute local path for ECC and Hytale.");
            foreach(string part in path.Substring(3).Split('\\','/'))
                if(part.EndsWith(".")||part.EndsWith(" "))throw new IOException("Select a canonical local path without traversal.");
            string full=Path.GetFullPath(path);
            if(new DriveInfo(Path.GetPathRoot(full)).DriveType==DriveType.Network)
                throw new IOException("Select an absolute local path for ECC and Hytale.");
            RegularParents(full);
            return full;
        }
        public static string StateRoot(string ecc,string game) {
            // The bridge also uses a downloader executable as the lock identity.
            // Only the portable root must already exist as a directory here.
            string app=LocalPath(ecc),server=LocalPath(game).TrimEnd('\\');
            if(!Directory.Exists(app))throw new IOException("Select an existing portable ECC directory.");
            if(app.StartsWith(server+"\\",StringComparison.OrdinalIgnoreCase)||app.Equals(server,StringComparison.OrdinalIgnoreCase))
                throw new IOException("Use a server folder separate from ECC.");
            string id;
            using(var hash=SHA256.Create())id=BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(server.ToUpperInvariant()))).Replace("-","");
            string state=Child(app,"Requirements/Hytale/"+id);
            string work=Child(app,"Requirements/GameWork");
            foreach(string path in new[]{state,work}){
                RegularParents(path);
                if((path+"\\").StartsWith(server+"\\",StringComparison.OrdinalIgnoreCase)||(server+"\\").StartsWith(path+"\\",StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Hytale cannot run inside ECC's work or state folder.");
            }
            return state;
        }
        public static string ManagedDownloader(string ecc,string game) {
            return Child(StateRoot(ecc,game),"hytale-downloader-windows-amd64.exe");
        }
        public static string DownloaderPath(string ecc,string game,string selected) {
            string managed=ManagedDownloader(ecc,game);
            if(File.Exists(managed))return managed;
            // Legacy or manually selected tools are inputs. Updates never replace those originals.
            string path=String.IsNullOrWhiteSpace(selected)?Child(game,"hytale-downloader-windows-amd64.exe"):
                LocalPath(Environment.ExpandEnvironmentVariables(selected));
            RegularParents(path);
            return path;
        }
        public static string NewWork(string ecc,string game,bool removed) {
            string state=StateRoot(ecc,game);
            if(removed)throw new IOException("ECC does not retain copies of removed server mods.");
            string path=Child(ecc,"Requirements/GameWork/Hytale-"+Guid.NewGuid().ToString("N"));
            RegularParents(path);
            Directory.CreateDirectory(path);
            if(!ActiveWork.TryAdd(path,state))throw new IOException("Hytale work directory already in use.");
            return path;
        }
        // Only use scratch folders allocated by this process. Never
        // adopt a lookalike or stale folder after a crash. Durable state is separate.
        static readonly ConcurrentDictionary<string,string> ActiveWork=new ConcurrentDictionary<string,string>(StringComparer.Ordinal);
        static string CheckWork(string path) {
            string state;
            if(String.IsNullOrEmpty(path)||!ActiveWork.TryGetValue(path,out state)||!Directory.Exists(path))
                throw new IOException("Use the current ECC Hytale work directory.");
            RegularParents(path);
            return state;
        }
        static void CheckDownloadPath(string path) {
            string work=Path.GetDirectoryName(path);
            CheckWork(work);
            if(path!=Child(work,"downloader.zip") && path!=Child(work,"download.jar"))
                throw new IOException("Download only the managed tool or mod into ECC staging.");
        }
        public static void ValidateSingleLink(FileStream stream) {
            ModChange.Identity(stream);
        }
        public static void ReleaseServerPackage(string work) {
            CheckWork(work);
            string package=Child(work,"package.zip");
            RegularParents(package);
            File.Delete(package);
        }
        public static void ClearWork(string path) {
            CheckWork(path);
            // Do not recurse through a junction introduced by an external process.
            try{ClearDirectory(path);}
            finally{string unused;ActiveWork.TryRemove(path,out unused);}
        }
        static void ClearDirectory(string path) {
            foreach(string item in Directory.GetFileSystemEntries(path)){
                var attributes=File.GetAttributes(item);
                if((attributes&FileAttributes.ReparsePoint)!=0)throw new IOException("Unexpected link in Hytale work folder.");
                if((attributes&FileAttributes.Directory)!=0)ClearDirectory(item);else File.Delete(item);
            }
            Directory.Delete(path,false);
        }
        public static Hashtable Apply(string stage,string root,string[] files,string state,object operation){
            throw new IOException("Install Hytale server files manually with the vendor installer, then refresh.");
        }
        public static Hashtable InstallDownloader(string ecc,string game,string work,object operation){
            if(CheckWork(work)!=StateRoot(ecc,game))
                throw new IOException("Downloader staging must belong to this ECC installation.");
            const string name="hytale-downloader-windows-amd64.exe";
            var change=new ModChange(Child(work,"flat/"+name),ManagedDownloader(ecc,game),null,null);
            return Commit(new List<ModChange>{change},operation,null);
        }

        public static void WriteText(string work,string target,string text){
            string state=CheckWork(work);
            if(target!=Child(state,"mod_notes.json") && target!=Child(state,"cf_mod_metadata.json"))
                throw new IOException("Save Hytale metadata only in the associated ECC state directory.");
            string source=Child(work,Guid.NewGuid().ToString("N")+".json");
            using(var writer=new StreamWriter(new FileStream(source,FileMode.CreateNew,FileAccess.Write,FileShare.None),new UTF8Encoding(true)))writer.Write(text);
            Commit(new List<ModChange>{new ModChange(source,target,null,null)},null,null);
        }
        public static void InstallLogin(string work,string root,string expected,object operation){
            if(CheckWork(work)!=root)throw new IOException("Save the downloader login only in the associated ECC state directory.");
            const string login=".hytale-downloader-credentials.json";
            Commit(new List<ModChange>{new ModChange(Child(work,login),Child(root,login),null,expected)},operation,null);
        }
        public static void InstallMod(string state,string source,string original,string destination,string review,
                                      string work,IDictionary versions,object operation){
            if(CheckWork(work)!=state || source!=Child(work,"download.jar"))
                throw new IOException("Use the staged Hytale mod and its associated ECC state directory.");
            bool same=String.Equals(original,destination,StringComparison.OrdinalIgnoreCase);
            if(same)throw new IOException("This mod update would replace a loaded filename. Install it manually with the server stopped.");
            if(String.IsNullOrEmpty(review))throw new IOException("Review the installed mod before updating.");
            ModChange.CheckModPaths(original,destination,false);
            // Identical JARs can be installed in several profiles. Bind the
            // reviewed mod pair to the game for which NewWork issued this state.
            string app=Directory.GetParent(state).Parent.Parent.FullName;
            if(StateRoot(app,new FileInfo(original).Directory.Parent.FullName)!=state)
                throw new IOException("Update mods only in the associated Hytale server directory.");
            ValidateMod(source);
            var changes=new List<ModChange>{new ModChange(source,destination,null,"missing")};
            foreach(string file in new[]{"cf_mod_metadata.json","mod_notes.json"})
                changes.Add(new ModChange(Child(work,file),Child(state,file),null,versions==null?null:(string)versions[file]));
            using(var retired=ModChange.HoldReviewed(original,review)){
                Commit(changes,operation,retired);
            }
        }
        static Hashtable Commit(List<ModChange> changes,object operation,FileStream retire){
            var clock=Stopwatch.StartNew();Trace(operation,"hytale-install-start");
            var outcome=PersistenceOutcome("install");
            int created=0,updated=0;
            try{
                var paths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                long memory=0;
                outcome["Phase"]="prepare_file";
                foreach(var change in changes){
                    Check(operation);
                    if(!paths.Add(change.Target))throw new IOException("Duplicate Hytale destination.");
                    change.Prepare(ref memory);
                    if(change.Existing)updated++;else created++;
                }
                outcome["Phase"]="commit";
                for(int i=0;i<changes.Count;i++){
                    Report(operation,"Installing verified files",i,changes.Count);Check(operation);
                    PersistenceIncrement(outcome,"CommitAttempts");
                    changes[i].Install();
                    PersistenceIncrement(outcome,"CommitReturns");
                }
                outcome["Phase"]="verify";
                foreach(var change in changes){Check(operation);change.Verify();}
                Report(operation,"Verified files installed",changes.Count,changes.Count);
                Check(operation);
                var result=new Hashtable{{"FilesCopied",created},{"FilesUpdated",updated},{"PersistenceOutcome",outcome}};
                // This is the final mutation. A renamed mod's reviewed original
                // remains in its load folder until all three replacements verify.
                if(retire!=null)ModChange.DeleteHeld(retire);
                outcome["Outcome"]="returned";
                Trace(operation,"hytale-install-created",created);Trace(operation,"hytale-install-updated",updated);Trace(operation,"hytale-install-success");
                return result;
            }catch(Exception error){
                var failures=new List<Exception>();
                Trace(operation,"hytale-install-rollback-start");
                for(int i=changes.Count-1;i>=0;i--){
                    try{
                        if(!changes[i].Changed)continue;
                        PersistenceIncrement(outcome,"RollbackAttempts");
                        changes[i].Rollback();
                        PersistenceIncrement(outcome,"RollbackReturns");
                    }catch(Exception ex){failures.Add(ex);}
                }
                outcome["RollbackFailures"]=failures.Count;
                outcome["Rollback"]=failures.Count==0?"calls_returned":"unconfirmed";
                outcome["Outcome"]=failures.Count==0?"failed_rollback_calls_returned":"failed_rollback_unconfirmed";
                Trace(operation,"hytale-install-rollback-files",(int)outcome["RollbackAttempts"]);
                Trace(operation,"hytale-install-rollback-errors",failures.Count);
                if(failures.Count==0)Trace(operation,"hytale-install-rollback-finished");
                Trace(operation,"hytale-install-failed");
                var failure=failures.Count==0?error:new IOException("Hytale rollback incomplete. Keep the server stopped and verify the installation before restarting.",error);
                failure.Data["Ecc.HytalePersistenceOutcome"]=outcome;
                failure.Data["Ecc.HytalePersistenceRollbackErrors"]=failures.ToArray();
                if(failure==error)throw;
                throw failure;
            }finally{
                foreach(var change in changes)change.Dispose();
                outcome["EndedUtc"]=DateTime.UtcNow;outcome["ElapsedMs"]=clock.Elapsed.TotalMilliseconds;
                Trace(operation,"hytale-install-ms",clock.ElapsedMilliseconds);
            }
        }
        // One mod-update target. A pathname (or even the expected bytes alone) is
        // not proof that we still own a file. Inspect and mutate the same handle.
        public sealed class ModChange : IDisposable {
            [StructLayout(LayoutKind.Sequential)] struct FileInfoNative {
                public uint Attributes;
                public System.Runtime.InteropServices.ComTypes.FILETIME Created,Accessed,Written;
                public uint Volume,SizeHigh,SizeLow,Links,IndexHigh,IndexLow;
            }
            [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
            static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint creation,uint flags,IntPtr template);
            [DllImport("kernel32.dll",SetLastError=true)]
            static extern bool GetFileInformationByHandle(SafeFileHandle handle,out FileInfoNative info);
            [DllImport("kernel32.dll",SetLastError=true)]
            static extern bool SetFileInformationByHandle(SafeFileHandle handle,int kind,byte[] data,uint length);

            static FileStream Open(string path,bool create) {
                // DELETE access, no sharing, OPEN_REPARSE_POINT. A busy or
                // unverifiable file stays in place and recovery is unconfirmed.
                var handle=CreateFile(path,create?0xC0010000u:0x80010000u,0,IntPtr.Zero,create?1u:3u,0x00200000,IntPtr.Zero);
                if(handle.IsInvalid){handle.Dispose();throw new IOException("Cannot exclusively open the mod file. Refresh and retry.");}
                try{return new FileStream(handle,create?FileAccess.ReadWrite:FileAccess.Read);}
                catch{handle.Dispose();throw;}
            }
            static string Digest(FileStream stream) {
                stream.Position=0;
                using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(stream));
            }
            internal static string Identity(FileStream stream) {
                FileInfoNative info;
                if(!GetFileInformationByHandle(stream.SafeFileHandle,out info) || info.Links!=1 ||
                    (info.Attributes&(uint)FileAttributes.ReparsePoint)!=0 || (info.IndexHigh|info.IndexLow)==0)
                    throw new IOException("Cannot verify Hytale file ownership.");
                return info.Volume+":"+info.IndexHigh+":"+info.IndexLow;
            }
            static string Stamp(FileStream stream,string review) {
                var id=Identity(stream);
                string digest=Digest(stream);
                if(!String.IsNullOrEmpty(review)){
                    // Match Get-ReviewedModContent's single-file row.
                    using(var sha=SHA256.Create())
                        if(BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes("F||"+digest))).Replace("-","")!=review)
                            throw new IOException("Mod contents changed after review. Refresh before retrying.");
                }
                return id+":"+digest;
            }
            static void Move(FileStream stream,string destination) {
                // FILE_RENAME_INFO. ReplaceIfExists=false, RootDirectory=NULL.
                byte[] name=Encoding.Unicode.GetBytes(Path.GetFullPath(destination));
                int lengthOffset=2*IntPtr.Size;
                byte[] data=new byte[lengthOffset+4+name.Length+2];
                BitConverter.GetBytes(name.Length).CopyTo(data,lengthOffset);
                name.CopyTo(data,lengthOffset+4);
                if(!SetFileInformationByHandle(stream.SafeFileHandle,3,data,(uint)data.Length))
                    throw new IOException("Mod destination unavailable or already exists. Refresh before retrying.");
            }
            internal static void CheckModPaths(string path,string destination,bool toggle){
                RegularParents(path);RegularParents(destination);
                var source=new FileInfo(path);var target=new FileInfo(destination);
                foreach(var file in new[]{source,target}){
                    if(!file.Extension.Equals(".jar",StringComparison.OrdinalIgnoreCase)||
                       !(file.Directory.Name=="mods"||file.Directory.Name=="mods_disabled")||file.Directory.Parent==null)
                        throw new IOException("Only mod JARs in Hytale mod directories are supported.");
                }
                if(!source.Directory.Parent.FullName.Equals(target.Directory.Parent.FullName,StringComparison.OrdinalIgnoreCase)||
                   toggle!=(source.Directory.Name!=target.Directory.Name)||
                   (toggle&&!source.Name.Equals(target.Name,StringComparison.OrdinalIgnoreCase)))
                    throw new IOException("Mod destination does not match this action.");
            }
            // Hold inputs and new outputs until the batch verifies. On failure,
            // retire only files created by these exact handles, never by name.
            public static void AddMods(string root,string[] sources,object operation){
                if(sources==null||sources.Length==0||!Directory.Exists(root))throw new IOException("Select an existing Hytale server and mod files.");
                var inputs=new List<FileStream>();var outputs=new List<FileStream>();
                var paths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                try{
                    foreach(string source in sources){
                        Check(operation);RegularParents(source);
                        if(Path.GetFullPath(source).StartsWith(Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))
                            throw new IOException("Choose a separate mod package. Use Toggle to change an installed mod.");
                        string name=Path.GetFileName(source);
                        if(!Path.IsPathRooted(source)||!Path.GetExtension(name).Equals(".jar",StringComparison.OrdinalIgnoreCase))
                            throw new IOException("Select a mod JAR.");
                        string path=Child(root,"mods/"+name);RegularParents(path);
                        if(!paths.Add(path)||File.Exists(path)||Directory.Exists(path))throw new IOException("A mod already exists at this destination.");
                        var input=File.OpenRead(source);inputs.Add(input);
                        Identity(input);ValidateMod(source);
                    }
                    for(int i=0;i<inputs.Count;i++){
                        Check(operation);
                        string target=Child(root,"mods/"+Path.GetFileName(sources[i]));
                        RegularParents(target);Directory.CreateDirectory(Path.GetDirectoryName(target));RegularParents(target);
                        var output=OpenWritable(target,true);outputs.Add(output);
                        var input=inputs[i];input.CopyTo(output);output.Flush(true);
                        if(Digest(output)!=Digest(input))throw new IOException("The new mod did not verify.");
                    }
                }catch(Exception failure){
                    int removed=0;
                    foreach(var output in outputs){
                        try{DeleteHeld(output);removed++;}catch(Exception cleanup){failure.Data["Ecc.HytaleAddCleanup"]=cleanup;}
                    }
                    failure.Data["Ecc.HytaleAddOutcome"]=new Hashtable{{"CopiesReturned",outputs.Count},{"DeleteReturned",removed},{"DeleteUnconfirmed",outputs.Count-removed}};
                    if(removed!=outputs.Count)throw new IOException("Could not remove every new mod. Inspect the mod folder before retrying.",failure);
                    throw;
                }finally{
                    foreach(var output in outputs)output.Dispose();
                    foreach(var input in inputs)input.Dispose();
                }
            }
            public static void MoveReviewed(string path,string destination,string review) {
                CheckModPaths(path,destination,true);
                using(var stream=Open(path,false)){
                    Stamp(stream,review);
                    Directory.CreateDirectory(Path.GetDirectoryName(destination));
                    CheckModPaths(path,destination,true);
                    Move(stream,destination);
                }
            }

            readonly string source,review,expected;
            public readonly string Target;
            FileStream incoming,previous,writer;
            string prior,next,installed;
            bool local;
            List<byte[]> undo;
            public bool Existing {get{return prior!=null;}}
            public bool Changed {get;private set;}
            internal ModChange(string stage,string target,string reviewed,string version){
                source=stage;Target=target;review=reviewed;expected=version;
            }
            public static FileStream HoldReviewed(string path,string review){
                RegularParents(path);
                var stream=Open(path,false);
                try{Stamp(stream,review);return stream;}catch{stream.Dispose();throw;}
            }
            public static void DeleteHeld(FileStream stream){
                if(!SetFileInformationByHandle(stream.SafeFileHandle,4,new byte[]{1,0,0,0},4))
                    throw new IOException("Could not retire the reviewed file.");
            }
            static FileStream OpenWritable(string path,bool create){
                var handle=CreateFile(path,0xC0010000u,0,IntPtr.Zero,create?1u:3u,0x00200000,IntPtr.Zero);
                if(handle.IsInvalid){handle.Dispose();throw new IOException("Cannot exclusively write the Hytale file. Check permissions and stop any process using it.");}
                try{return new FileStream(handle,FileAccess.ReadWrite);}
                catch{handle.Dispose();throw;}
            }
            [StructLayout(LayoutKind.Sequential)] struct MemoryStatus {
                public uint Size,Load;
                public ulong Physical,Available,Commit,CommitAvailable,Virtual,VirtualAvailable,Extended;
            }
            [DllImport("kernel32.dll")]static extern bool GlobalMemoryStatusEx(ref MemoryStatus info);
            static string HashPart(string stamp){return stamp.Substring(stamp.LastIndexOf(':')+1);}
            public void Prepare(ref long memory){
                RegularParents(source);RegularParents(Target);
                local=String.Equals(Path.GetPathRoot(source),Path.GetPathRoot(Target),StringComparison.OrdinalIgnoreCase);
                incoming=File.OpenRead(source);
                next=Stamp(incoming,null);
                if(Directory.Exists(Target))throw new IOException("A folder blocks a Hytale installation file.");
                if(!File.Exists(Target)){
                    if(!String.IsNullOrEmpty(review)||(!String.IsNullOrEmpty(expected)&&expected!="missing"))throw new IOException("Reviewed file is missing. Refresh and try again.");
                    return;
                }
                if(expected=="missing"||(File.GetAttributes(Target)&FileAttributes.ReadOnly)!=0)
                    throw new IOException("Hytale destination already exists or is read-only. Refresh and try again.");
                // Let ReplaceFile unlink the old name while this read handle
                // keeps its original contents accessible until the operation ends.
                if(local)previous=File.Open(Target,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete);
                else writer=OpenWritable(Target,false);
                prior=Stamp(previous??writer,review);
                if(!String.IsNullOrEmpty(expected)&&expected!="exists"&&HashPart(prior).Replace("-","")!=expected)
                    throw new IOException("Hytale file changed during this action. Refresh and try again.");
                if(!local){
                    // A rename cannot span volumes. Reserve bounded, process-only
                    // rollback data before touching any installed file.
                    var status=new MemoryStatus();status.Size=(uint)Marshal.SizeOf(status);
                    memory=checked(memory+writer.Length);
                    if(!GlobalMemoryStatusEx(ref status)||(ulong)memory>Math.Min(status.Available,status.CommitAvailable)/3)
                        throw new IOException("Not enough free memory to update Hytale safely across drives. Free memory or use the same drive as ECC.");
                    undo=new List<byte[]>();writer.Position=0;
                    while(writer.Position<writer.Length){
                        var block=new byte[(int)Math.Min(4194304,writer.Length-writer.Position)];
                        for(int n=0;n<block.Length;){int read=writer.Read(block,n,block.Length-n);if(read==0)throw new EndOfStreamException();n+=read;}
                        undo.Add(block);
                    }
                }
            }
            public void Install(){
                RegularParents(Target);Directory.CreateDirectory(Path.GetDirectoryName(Target));
                if(local){
                    if(Existing){
                        using(var current=File.Open(Target,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete))
                            if(Identity(current)!=Identity(previous))throw new IOException("Hytale destination changed during installation.");
                    }
                    incoming.Dispose();incoming=null;
                    if(Existing)File.Replace(source,Target,null,true);else File.Move(source,Target);
                    installed=next;Changed=true;
                }else{
                    if(!Existing)writer=OpenWritable(Target,true);
                    Changed=true;
                    incoming.Position=0;writer.Position=0;incoming.CopyTo(writer);writer.SetLength(incoming.Length);writer.Flush(true);
                    installed=Stamp(writer,null);
                    if(HashPart(installed)!=HashPart(next))throw new IOException("Cross-drive Hytale transfer did not verify.");
                }
            }
            public void Verify(){
                if(writer!=null)return; // Cross-volume targets remain exclusively held after readback.
                using(var current=File.OpenRead(Target)){
                    if(Stamp(current,null)!=installed)throw new IOException("Hytale installation changed before verification.");
                }
            }
            public void Rollback(){
                RegularParents(Target);
                if(writer==null){
                    writer=OpenWritable(Target,false);
                    if(Stamp(writer,null)!=installed)throw new IOException("Refusing to undo changes made by another process.");
                }
                if(!Existing){DeleteHeld(writer);return;}
                writer.Position=0;
                if(previous!=null){previous.Position=0;previous.CopyTo(writer);}
                else foreach(byte[] block in undo)writer.Write(block,0,block.Length);
                writer.SetLength(writer.Position);writer.Flush(true);
                if(Digest(writer)!=HashPart(prior))throw new IOException("Hytale file rollback did not verify.");
            }
            public void Dispose(){
                if(incoming!=null)incoming.Dispose();
                if(previous!=null)previous.Dispose();
                if(writer!=null)writer.Dispose();
                if(undo!=null)undo.Clear();
            }
        }
    }
}
