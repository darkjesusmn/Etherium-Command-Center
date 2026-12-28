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
            operation.GetType().GetMethod("Report",new[]{typeof(string),typeof(long),typeof(long)}).Invoke(operation,new object[]{stage,completed,total});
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
        public static Hashtable Run(string executable,string arguments,string directory,int seconds,object operation,ConcurrentQueue<string> logs) {
            Trace(operation,"hytale-process-run-start");
            var queue=new ConcurrentQueue<string>();var stdout=new StringBuilder();var stderr=new StringBuilder();var guard=new object();
            var health=new OutputCaptureHealth(false);string outcome="failed";Exception primary=null;Hashtable result=null;
            using(var process=new Process()){
                process.StartInfo=new ProcessStartInfo(executable,arguments??""){WorkingDirectory=directory,UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true,CreateNoWindow=true};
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
            bool download=arguments.StartsWith("-download-path ",StringComparison.Ordinal);
            string failureKind="exit";
            Trace(operation,"hytale-process-auth-start");
            var queue=new ConcurrentQueue<string>();
            var health=new OutputCaptureHealth(true);string outcome="failed";Exception primary=null;Hashtable result=null;
            string version=null;bool urlObserved=false,codeObserved=false,versionObserved=false,loginConfirmed=false;
            using(var process=new Process()){
                process.StartInfo=new ProcessStartInfo(executable,arguments){WorkingDirectory=directory,UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true,CreateNoWindow=true};
                DataReceivedEventHandler receive=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(false,e.Data);if(line!=null)health.Enqueue(queue,line,false);};
                DataReceivedEventHandler receiveError=delegate(object sender,DataReceivedEventArgs e){string line=health.Observe(true,e.Data);if(line!=null)health.Enqueue(queue,line,false);};
                process.OutputDataReceived+=receive;process.ErrorDataReceived+=receiveError;
                var clock=Stopwatch.StartNew();
                bool started=false;
                try{
                    Report(operation,download?"Downloading server package":arguments=="-print-version"?"Checking server version":"Checking downloader login");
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
                            if(download){
                                var progress=System.Text.RegularExpressions.Regex.Match(line,@"(?<!\d)(100|[0-9]{1,2})(?:\.\d+)?%");
                                if(progress.Success){
                                    // Some builds have no explicit login message. The protected
                                    // package transfer itself confirms access once bytes arrive.
                                    if(urlObserved && !loginConfirmed && arguments.StartsWith("-download-path \"",StringComparison.Ordinal) && arguments.EndsWith("\"",StringComparison.Ordinal)){
                                        var package=new FileInfo(arguments.Substring(16,arguments.Length-17));
                                        if(package.Exists && package.Length>0){
                                            loginConfirmed=true;
                                            Report(operation,"Downloader login confirmed");
                                        }
                                    }
                                    Report(operation,"Downloader progress",Int64.Parse(progress.Groups[1].Value),100);
                                }
                            }
                            var v=System.Text.RegularExpressions.Regex.Match(line,@"^\s*(?:Version:\s*)?(\d{4}\.\d{2}\.\d{2}-[A-Za-z0-9._-]+|\d+\.\d+\.\d+(?:[-+][A-Za-z0-9._-]+)?)\s*$");
                            if(v.Success){version=v.Groups[1].Value;if(!versionObserved){versionObserved=true;Trace(operation,"hytale-auth-version-observed");}}
                        }
                        if(clock.Elapsed.TotalSeconds>seconds)throw new TimeoutException("Downloader authorization timed out; retry to obtain a new device code.");
                    }while(!exited);
                    Trace(operation,process.ExitCode==0?"hytale-process-exit-zero":"hytale-process-exit-nonzero");
                    if(process.ExitCode==0 && (download || version!=null) && urlObserved && !loginConfirmed)Report(operation,"Downloader login confirmed");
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
                long total=response.ContentLength;Directory.CreateDirectory(Path.GetDirectoryName(destination));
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
            var uri=new Uri(url);if(uri.Scheme!="https" && !(uri.Scheme=="http"&&uri.IsLoopback))throw new IOException("Downloads require HTTPS.");
            var request=(HttpWebRequest)WebRequest.Create(uri);request.AllowAutoRedirect=true;request.UserAgent="EtheriumCommandCenter/0.9";request.ReadWriteTimeout=timeoutSeconds*1000;
            if(headers!=null)foreach(DictionaryEntry entry in headers){if((string)entry.Key=="Accept")request.Accept=Convert.ToString(entry.Value);else request.Headers[(string)entry.Key]=Convert.ToString(entry.Value);}
            return ReceiveDownload(request.GetResponseAsync,request.Abort,
                path=>new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None),File.Delete,destination,operation,timeoutSeconds);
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
        static void ValidateEntries(ZipArchive zip,string destination){
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var entry in zip.Entries){
                string name=entry.FullName.Replace('\\','/');if(name.StartsWith("/")||name.Split('/').Length==0)throw new IOException("Archive contains an absolute path.");
                foreach(string part in name.Split('/'))if(part==".."||part==".")throw new IOException("Archive contains path traversal.");
                Child(destination,name);if(((entry.ExternalAttributes>>16)&0xF000)==0xA000)throw new IOException("Archive contains a symbolic link.");
                if(!names.Add(name.TrimEnd('/')))throw new IOException("Archive contains duplicate destination paths: "+name);
            }
        }
        public static string[] Stage(string zipPath,string destination,bool server,object operation){
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="failed";
            var diagnosticClock=Stopwatch.StartNew();Trace(operation,"hytale-stage-start");
            try{
            Directory.CreateDirectory(destination);var staged=new List<string>();
            using(var zip=ZipFile.OpenRead(zipPath)){
                ValidateEntries(zip,destination);long total=zip.Entries.Count;long index=0;
                Trace(operation,"hytale-stage-entries-validated",total);
                foreach(var entry in zip.Entries){Check(operation);index++;Report(operation,"Extracting verified package",index,total);if(entry.FullName.EndsWith("/")||entry.FullName.EndsWith("\\"))continue;
                    string name=entry.FullName.Replace('\\','/');
                    if(server){if(name.Equals("Assets.zip",StringComparison.OrdinalIgnoreCase))name="Assets.zip";else if(name.StartsWith("Server/",StringComparison.OrdinalIgnoreCase))name=name.Substring(7);else continue;}
                    string path=Child(destination,name);Directory.CreateDirectory(Path.GetDirectoryName(path));using(var input=entry.Open())using(var output=new FileStream(path,FileMode.CreateNew)){input.CopyTo(output);}
                    staged.Add(name);
                }
            }
            if(server){ValidateZip(Child(destination,"HytaleServer.jar"));ValidateZip(Child(destination,"Assets.zip"));}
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
            return new HashSet<string>{"universe","worlds","mods","mods_disabled","logs","backups","config","configs","config.json","permissions.json","whitelist.json","bans.json","auth.json","credentials.json","cf_mod_metadata.json","mod_notes.json"}.Contains(first);
        }
        static Hashtable PersistenceOutcome(string kind){return new Hashtable{
            {"Id",Guid.NewGuid().ToString("N")},{"Kind",kind},{"StartedUtc",DateTime.UtcNow},{"EndedUtc",null},{"ElapsedMs",null},
            {"Phase","preparation"},{"Outcome","running"},{"BackupAttempts",0},{"BackupReturns",0},{"CommitAttempts",0},{"CommitReturns",0},
            {"CleanupAttempts",0},{"CleanupReturns",0},{"CleanupFailures",0},{"Temporary","not_created"},
            {"RollbackAttempts",0},{"RollbackReturns",0},{"RollbackFailures",0},{"RollbackUnobserved",0},{"UnconfirmedCommits",0},{"Rollback","not_requested"}
        };}
        static void PersistenceIncrement(Hashtable outcome,string key){outcome[key]=(int)outcome[key]+1;}
        static Exception CleanupPersistenceTemp(string temporary,bool committed,Hashtable outcome){
            // Move/Replace consumed this invocation's temp on returned commit.
            // Do not inspect/delete a later arrival at that now-unowned name.
            if(committed){outcome["Temporary"]="consumed_by_commit";return null;}
            try{
                if(File.Exists(temporary)){
                    PersistenceIncrement(outcome,"CleanupAttempts");File.Delete(temporary);
                    PersistenceIncrement(outcome,"CleanupReturns");outcome["Temporary"]="delete_returned";
                }else outcome["Temporary"]="not_observed"; // Exists=false can also mean unavailable.
                return null;
            }catch(Exception error){PersistenceIncrement(outcome,"CleanupFailures");outcome["Temporary"]="unconfirmed";return error;}
        }
        static void AttachPersistenceOutcome(Exception error,Hashtable outcome,Exception cleanup){
            try{error.Data["Ecc.HytalePersistenceOutcome"]=outcome;if(cleanup!=null)error.Data["Ecc.HytalePersistenceCleanupError"]=cleanup;}catch{}
        }
        public static Hashtable Apply(string stage,string root,string[] files,string backup,object operation){
            var diagnosticClock=Stopwatch.StartNew();Trace(operation,"hytale-install-start");
            var outcome=PersistenceOutcome("install");
            try{
            outcome["Phase"]="backup_directory";
            Directory.CreateDirectory(backup);var touched=new List<KeyValuePair<string,bool>>(files==null?0:files.Length);int created=0,updated=0;string current="";
            try{
                for(int i=0;i<files.Length;i++){
                    outcome["Phase"]="prepare_file";outcome["Temporary"]="not_created";
                    string relative=files[i],source=Child(stage,relative),target=Child(root,relative),saved=Child(backup,relative);current=relative;
                    Report(operation,"Installing verified files",i,files.Length);
                    Directory.CreateDirectory(Path.GetDirectoryName(target));bool existing=File.Exists(target);
                    if(existing){Directory.CreateDirectory(Path.GetDirectoryName(saved));PersistenceIncrement(outcome,"BackupAttempts");File.Copy(target,saved,false);PersistenceIncrement(outcome,"BackupReturns");}
                    string temporary=Child(root,relative+".ecc-"+Guid.NewGuid().ToString("N")+".tmp");
                    Exception primary=null;Exception cleanup=null;bool committed=false;
                    try{
                        outcome["Phase"]="stage_file";outcome["Temporary"]="copy_attempted";File.Copy(source,temporary,false);outcome["Temporary"]="created";
                        outcome["Phase"]="commit";PersistenceIncrement(outcome,"CommitAttempts");
                        if(existing)File.Replace(temporary,target,null,true);else File.Move(temporary,target);
                        committed=true;PersistenceIncrement(outcome,"CommitReturns");
                        // Capacity was reserved before IO. Record returned commit
                        // before any subsequent completion/reporting can fail.
                        touched.Add(new KeyValuePair<string,bool>(relative,existing));if(existing)updated++;else created++;
                    }catch(Exception error){primary=error;}
                    finally{cleanup=CleanupPersistenceTemp(temporary,committed,outcome);}
                    if(primary!=null || cleanup!=null){
                        var failure=primary??cleanup;AttachPersistenceOutcome(failure,outcome,primary!=null?cleanup:null);
                        ExceptionDispatchInfo.Capture(failure).Throw();
                    }
                }
                outcome["Phase"]="completion";
                Report(operation,"Verified files installed",files.Length,files.Length);
                Trace(operation,"hytale-install-created",created);Trace(operation,"hytale-install-updated",updated);Trace(operation,"hytale-install-success");
                outcome["Outcome"]="returned";
                return new Hashtable{{"FilesCopied",created},{"FilesUpdated",updated},{"PersistenceOutcome",outcome}};
            }catch(Exception original){
                Trace(operation,"hytale-install-rollback-start");Trace(operation,"hytale-install-rollback-files",touched.Count);
                outcome["UnconfirmedCommits"]=(int)outcome["CommitAttempts"]-(int)outcome["CommitReturns"];
                // An unreturned commit may have effects; do not destructively
                // "restore" that unknown target or assert it was rolled back.
                var errors=new List<Exception>();touched.Reverse();foreach(var change in touched){try{
                    PersistenceIncrement(outcome,"RollbackAttempts");
                    string target=Child(root,change.Key),saved=Child(backup,change.Key);
                    // A missing/unavailable original backup is not permission
                    // to delete an updated preexisting file. Retain uncertainty.
                    if(change.Value){if(File.Exists(saved))File.Copy(saved,target,true);else{PersistenceIncrement(outcome,"RollbackUnobserved");continue;}}
                    else if(File.Exists(target))File.Delete(target);
                    else{PersistenceIncrement(outcome,"RollbackUnobserved");continue;}
                    PersistenceIncrement(outcome,"RollbackReturns");
                }catch(Exception ex){errors.Add(ex);PersistenceIncrement(outcome,"RollbackFailures");}}
                Trace(operation,"hytale-install-rollback-errors",errors.Count);
                bool uncertain=errors.Count>0 || (int)outcome["RollbackUnobserved"]>0 || (int)outcome["UnconfirmedCommits"]>0 || touched.Count!=(int)outcome["CommitReturns"];
                outcome["Rollback"]=uncertain?"unconfirmed":"calls_returned";outcome["Outcome"]=uncertain?"failed_rollback_unconfirmed":"failed_rollback_calls_returned";
                if(!uncertain)Trace(operation,"hytale-install-rollback-finished");
                var failure=new IOException("Install failed at "+current+". Rollback calls returned="+outcome["RollbackReturns"]+"/"+outcome["RollbackAttempts"]+"; unobserved rollback inputs="+outcome["RollbackUnobserved"]+"; unconfirmed commits="+outcome["UnconfirmedCommits"]+"; cleanup failures="+outcome["CleanupFailures"]+". Inspect recovery files: "+backup+". "+original.Message,original);
                AttachPersistenceOutcome(failure,outcome,null);failure.Data["Ecc.HytalePersistenceRollbackErrors"]=errors.ToArray();throw failure;
            }
            }catch(Exception failure){if((string)outcome["Outcome"]=="running")outcome["Outcome"]="failed";AttachPersistenceOutcome(failure,outcome,null);Trace(operation,"hytale-install-failed");throw;}
            finally{outcome["EndedUtc"]=DateTime.UtcNow;outcome["ElapsedMs"]=diagnosticClock.Elapsed.TotalMilliseconds;Trace(operation,"hytale-install-ms",diagnosticClock.ElapsedMilliseconds);}
        }
        // One mod-update target. A pathname (or even the expected bytes alone) is
        // not proof that we still own a file. Inspect and mutate the same handle.
        public sealed class ModChange {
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

            readonly string path,backup,before;
            string installed;
            bool removed;
            public bool Changed { get { return removed || installed!=null; } }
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
            static string Stamp(FileStream stream,string review) {
                FileInfoNative info;
                if(!GetFileInformationByHandle(stream.SafeFileHandle,out info) || info.Links!=1 ||
                    (info.Attributes&(uint)FileAttributes.ReparsePoint)!=0 || (info.IndexHigh|info.IndexLow)==0)
                    throw new IOException("Cannot verify mod file ownership.");
                string digest=Digest(stream);
                if(!String.IsNullOrEmpty(review)){
                    // Match Get-ReviewedModContent's single-file row.
                    using(var sha=SHA256.Create())
                        if(BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes("F||"+digest))).Replace("-","")!=review)
                            throw new IOException("Mod contents changed after review. Refresh before retrying.");
                }
                return info.Volume+":"+info.IndexHigh+":"+info.IndexLow+":"+digest;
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
            public static void MoveReviewed(string path,string destination,string review) {
                using(var stream=Open(path,false)){
                    Stamp(stream,review);
                    Move(stream,destination);
                }
            }
            public ModChange(string path,string backup,string review) {
                this.path=path;this.backup=backup;
                if(!String.IsNullOrEmpty(backup) && File.Exists(path)){
                    using(var original=File.OpenRead(path)){
                        before=Stamp(original,review);
                        Directory.CreateDirectory(Path.GetDirectoryName(backup));
                        File.Copy(path,backup,false);
                    }
                }
            }
            public void CheckMap(string expected) {
                if((before==null?"missing":before.Substring(before.LastIndexOf(':')+1).Replace("-",""))!=expected)
                    throw new IOException("Mod metadata changed during update. Refresh before retrying.");
            }
            void Remove(string expected) {
                using(var stream=Open(path,false)){
                    if(expected==null || Stamp(stream,null)!=expected)
                        throw new IOException("Mod file changed during replacement. Inspect the recovery files before retrying.");
                    if(!SetFileInformationByHandle(stream.SafeFileHandle,4,new byte[]{1,0,0,0},4))
                        throw new IOException("Could not retire the verified mod file.");
                }
            }
            public void Retire() {
                Remove(before);
                removed=true;
            }
            void Install(Stream source,string stage) {
                using(var stream=Open(stage,true)){
                    source.CopyTo(stream);
                    stream.Flush(true);
                    string stamp=Stamp(stream,null);
                    if(before!=null)Retire();
                    Move(stream,path);
                    installed=stamp;
                }
            }
            public void InstallJar(string source,string stage) {
                using(var input=File.OpenRead(source))Install(input,stage);
            }
            public void InstallMap(string text) {
                using(var source=new MemoryStream()){
                    using(var writer=new StreamWriter(source,new UTF8Encoding(true),1024,true))writer.Write(text);
                    source.Position=0;
                    Install(source,backup+".pending");
                }
            }
            public void VerifyInstalled() {
                using(var stream=File.OpenRead(path)){
                    if(Stamp(stream,null)!=installed)throw new IOException("Mod file changed before the update finished. Refresh before retrying.");
                }
            }
            public void Rollback() {
                if(installed!=null)Remove(installed);
                if(removed){
                    using(var stream=File.OpenRead(backup)){
                        if(!before.EndsWith(":"+Digest(stream),StringComparison.Ordinal))
                            throw new IOException("Mod recovery bytes changed.");
                        File.Copy(backup,path,false);
                    }
                }
            }
        }
        public static void WriteAtomic(string path,string text){
            var clock=Stopwatch.StartNew();var outcome=PersistenceOutcome("atomic");
            string temp=path+".ecc-"+Guid.NewGuid().ToString("N")+".tmp";Exception primary=null,cleanup=null;bool committed=false;
            try{
                try{
                    outcome["Phase"]="stage_file";outcome["Temporary"]="write_attempted";File.WriteAllText(temp,text,new UTF8Encoding(true));outcome["Temporary"]="created";
                    outcome["Phase"]="commit";PersistenceIncrement(outcome,"CommitAttempts");
                    if(File.Exists(path))File.Replace(temp,path,null,true);else File.Move(temp,path);
                    committed=true;PersistenceIncrement(outcome,"CommitReturns");outcome["Outcome"]="returned";
                }catch(Exception error){primary=error;}
                finally{cleanup=CleanupPersistenceTemp(temp,committed,outcome);}
                if(primary!=null || cleanup!=null){
                    outcome["Outcome"]="failed";outcome["UnconfirmedCommits"]=(int)outcome["CommitAttempts"]-(int)outcome["CommitReturns"];
                    var failure=primary??cleanup;AttachPersistenceOutcome(failure,outcome,primary!=null?cleanup:null);ExceptionDispatchInfo.Capture(failure).Throw();
                }
            }finally{outcome["EndedUtc"]=DateTime.UtcNow;outcome["ElapsedMs"]=clock.Elapsed.TotalMilliseconds;}
        }
    }
}
