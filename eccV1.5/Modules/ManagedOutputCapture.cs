using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    public sealed class ManagedCaptureFault {
        public readonly string Stream,Phase,FailureKind;
        public readonly DateTime CaptureStartedUtc,DetectedUtc;
        public readonly double CaptureElapsedMs;
        public readonly int ReaderThreadId;
        internal ManagedCaptureFault(Exception error,string stream,string phase,DateTime started,long stamp) {
            Stream=stream;Phase=phase;
            FailureKind=error is UnauthorizedAccessException?"access_denied":error is IOException?"io":error is ObjectDisposedException?"disposed":"other";
            CaptureStartedUtc=started;DetectedUtc=DateTime.UtcNow;
            CaptureElapsedMs=Math.Max(0,(Stopwatch.GetTimestamp()-stamp)*1000.0/Stopwatch.Frequency);
            ReaderThreadId=Thread.CurrentThread.ManagedThreadId;
        }
    }
    // A line writer with no managed file buffer. Failed writes remain uncertain;
    // Flush/Dispose cannot replay buffered payload during later explicit cleanup.
    // Keep the prior legacy UTF-8 preamble and platform newline behavior.
    internal sealed class CaptureUtf8Writer : TextWriter {
        readonly Action<string,string> portableGuard;
        readonly string applicationRoot;
        string capturePath;
        int remaining;
        long checkedAt;
        internal CaptureUtf8Writer(string root,Action<string,string> guard) {
            applicationRoot=root;portableGuard=guard;
        }
        // Managed capture also compiles without the GUI log writer.
        [StructLayout(LayoutKind.Sequential)] struct FileInformation {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME Created,Accessed,Written;
            public uint Volume,SizeHigh,SizeLow,Links,IndexHigh,IndexLow;
        }
        [DllImport("kernel32.dll",SetLastError=true)] static extern bool GetFileInformationByHandle(SafeFileHandle handle,out FileInformation information);
        FileStream stream;
        readonly byte[] buffer=new byte[4096];
        static readonly byte[] newline=Encoding.UTF8.GetBytes(Environment.NewLine);
        public override Encoding Encoding {get{return Encoding.UTF8;}}
        internal void Open(string path) {
            capturePath=path;
            if(portableGuard!=null)portableGuard(applicationRoot,path);
            if(!Path.IsPathRooted(path) || path.IndexOf(':',2)>=0)throw new IOException("Invalid capture path.");
            for(string item=Path.GetFullPath(path);!String.IsNullOrEmpty(item);item=Path.GetDirectoryName(item)){
                try {if((File.GetAttributes(item)&FileAttributes.ReparsePoint)!=0)throw new IOException("Linked capture storage is excluded.");}
                catch(FileNotFoundException){}
                catch(DirectoryNotFoundException){}
            }
            stream=new FileStream(path,FileMode.Append,FileAccess.Write,FileShare.Read,1);
            FileInformation info;
            if(!GetFileInformationByHandle(stream.SafeFileHandle,out info) || info.Links!=1 ||
               (info.Attributes&(uint)(FileAttributes.Directory|FileAttributes.ReparsePoint))!=0)
                throw new IOException("Cannot verify single-file capture ownership.");
            if(stream.Length==0){byte[] bom=Encoding.UTF8.GetPreamble();stream.Write(bom,0,bom.Length);}
        }
        public override void WriteLine(string value) {
            if(stream==null)throw new ObjectDisposedException("CaptureUtf8Writer");
            // A later profile edit can claim a running server's output folder.
            // On refusal Drain continues consuming both pipes without replay.
            if(portableGuard!=null){
                if(remaining==0 || Stopwatch.GetTimestamp()-checkedAt>=Stopwatch.Frequency/4){
                    portableGuard(applicationRoot,capturePath);
                    remaining=32;checkedAt=Stopwatch.GetTimestamp();
                }
                remaining--;
            }
            int offset=0;
            while(offset<value.Length) {
                int count=Math.Min(1024,value.Length-offset);
                // String chunks must not split a valid UTF-16 surrogate pair.
                if(offset+count<value.Length && Char.IsHighSurrogate(value[offset+count-1]) && Char.IsLowSurrogate(value[offset+count]))count--;
                int bytes=Encoding.UTF8.GetBytes(value,offset,count,buffer,0);offset+=count;
                if(offset==value.Length && bytes+newline.Length<=buffer.Length) {
                    Buffer.BlockCopy(newline,0,buffer,bytes,newline.Length);
                    stream.Write(buffer,0,bytes+newline.Length);return;
                }
                stream.Write(buffer,0,bytes);
            }
            stream.Write(newline,0,newline.Length);
        }
        public override void Flush(){if(stream!=null)stream.Flush();}
        protected override void Dispose(bool disposing){if(disposing && stream!=null){stream.Dispose();stream=null;}base.Dispose(disposing);}
    }
    public sealed class ManagedOutputCapture {
        Action<string,string> portableGuard;
        string applicationRoot;
        public void BindPortableGuard(string root,Type diagnostics) {
            if(diagnostics==null)throw new InvalidOperationException("Capture storage policy unavailable.");
            var method=diagnostics.GetMethod("AssertPortableWrite",new[]{typeof(string),typeof(string)});
            lock(gate){
                if(startAttempted)throw new InvalidOperationException("Capture guard must be set before startup.");
                portableGuard=(Action<string,string>)Delegate.CreateDelegate(typeof(Action<string,string>),method);
                applicationRoot=root;
            }
        }
        readonly object gate=new object(),outputGate=new object();
        readonly Process process;
        readonly string path;
        TextReader output,error;
        TextWriter writer;
        Thread outputThread,errorThread;
        bool startAttempted,flushAttempted;
        int released,writeFaulted;
        long observed,written,flushed,discarded,empty;
        long faultObservationFailures;
        DateTime startedUtc;
        long startedStamp;
        ManagedCaptureFault fault;
        Exception firstError;
        public readonly string Generation=Guid.NewGuid().ToString("N");
        public ManagedCaptureFault CaptureFault {get{return Interlocked.CompareExchange(ref fault,null,null);}}
        public bool IsReleased {get{return Thread.VolatileRead(ref released)!=0;}}
        public long ObservedNonEmptyLines {get{return Interlocked.Read(ref observed);}}
        public long WriteReturnedLines {get{return Interlocked.Read(ref written);}}
        public long FlushReturnedLines {get{return Interlocked.Read(ref flushed);}}
        public long DiscardedAfterWriterFault {get{return Interlocked.Read(ref discarded);}}
        public long SkippedEmptyLines {get{return Interlocked.Read(ref empty);}}
        public long FaultObservationFailures {get{return Interlocked.Read(ref faultObservationFailures);}}
        internal Exception FirstError {get{return Interlocked.CompareExchange(ref firstError,null,null);}}
        public ManagedOutputCapture(Process process,string path) {
            if(process==null)throw new ArgumentNullException("process");
            if(String.IsNullOrEmpty(path))throw new ArgumentException("Capture path is required.","path");
            this.process=process;this.path=path;
        }
        // Internal stream seam permits isolated IO/partial-ownership tests. The
        // application always uses the process/path constructor and owned file.
        internal ManagedOutputCapture(Process process,TextReader output,TextReader error,TextWriter writer) {
            this.process=process;this.output=output;this.error=error;this.writer=writer;
        }
        void RecordFault(Exception cause,string stream,string phase) {
            try {
                if(CaptureFault!=null)return;
                var value=new ManagedCaptureFault(cause,stream,phase,startedUtc,startedStamp);
                // Only a scalar first fault is public. Private causes/payloads
                // never leave through this observer or a per-line logger.
                if(Interlocked.CompareExchange(ref fault,value,null)==null)Interlocked.CompareExchange(ref firstError,cause,null);
            }catch{Interlocked.Increment(ref faultObservationFailures);}
        }
        void Drain(TextReader reader,string stream) {
            string phase="read";
            try {
                while(true) {
                    phase="read";string line=reader.ReadLine();if(line==null)break;
                    if(line.Length==0){Interlocked.Increment(ref empty);continue;}
                    Interlocked.Increment(ref observed);
                    lock(outputGate) {
                        // After an uncertain write/flush, keep draining pipes
                        // without replaying the line or repeatedly hitting IO.
                        if(Thread.VolatileRead(ref writeFaulted)!=0){Interlocked.Increment(ref discarded);continue;}
                        try {
                            phase="write";writer.WriteLine(line);
                            Interlocked.Increment(ref written);
                            phase="flush";writer.Flush();
                            Interlocked.Increment(ref flushed);
                        } catch(Exception cause) {
                            Interlocked.Exchange(ref writeFaulted,1);RecordFault(cause,stream,phase);
                        }
                    }
                }
            } catch(Exception cause) {RecordFault(cause,stream,phase);}
        }
        // Also compiled alone by Add-Type. The desktop worker owns the optional numeric collector.
        private static void RecordWorkerSpan(string name, long since, bool failed) {
            try {
                var work=AppDomain.CurrentDomain.GetData("Ecc.WorkerTiming") as System.Collections.Hashtable;
                if(work==null)return;
                double ms=(System.Diagnostics.Stopwatch.GetTimestamp()-since)*1000.0/System.Diagnostics.Stopwatch.Frequency;
                lock(work.SyncRoot) {
                    var row=work[name] as System.Collections.Hashtable;
                    if(row==null)work[name]=row=new System.Collections.Hashtable();
                    row["calls"]=Convert.ToInt32(row["calls"])+1;
                    row["errors"]=Convert.ToInt32(row["errors"])+(failed?1:0);
                    row["ms"]=Convert.ToDouble(row["ms"])+ms;
                }
            } catch(Exception) { /* Timing must never affect the caller. */ }
        }
        public void Start() {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                StartMeasured();
                failed=false;
            } finally { RecordWorkerSpan("ManagedOutputCapture.Start",since,failed); }
        }
        private void StartMeasured() {
            lock(gate) {
                if(startAttempted || IsReleased)throw new InvalidOperationException("Capture start was already attempted; retain this owner for cleanup.");
                startAttempted=true;startedUtc=DateTime.UtcNow;startedStamp=Stopwatch.GetTimestamp();
                try {
                    if(writer==null){var file=new CaptureUtf8Writer(applicationRoot,portableGuard);writer=file;file.Open(path);}
                    if(output==null)output=process.StandardOutput;
                    if(error==null)error=process.StandardError;
                    outputThread=new Thread(delegate(){Drain(output,"stdout");});outputThread.IsBackground=true;
                    errorThread=new Thread(delegate(){Drain(error,"stderr");});errorThread.IsBackground=true;
                    outputThread.Start();errorThread.Start();
                }catch(Exception cause){RecordFault(cause,"owner","setup");throw;}
            }
        }
        static int Remaining(Stopwatch clock,int timeout){return Math.Max(0,timeout-(int)Math.Min(Int32.MaxValue,clock.ElapsedMilliseconds));}
        static void Join(Thread thread,Stopwatch clock,int timeout) {
            if(thread==null || (thread.ThreadState & System.Threading.ThreadState.Unstarted)!=0)return;
            if(!thread.Join(Remaining(clock,timeout)))throw new TimeoutException("Managed output reader is still draining; capture ownership retained.");
        }
        void CleanupStep(Action action,string phase,ref Exception primary,List<Exception> secondary) {
            try{action();}catch(Exception cause){RecordFault(cause,"owner",phase);if(primary==null)primary=cause;else secondary.Add(cause);}
        }
        public void CompleteCapture(int timeoutMilliseconds) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                CompleteCaptureMeasured(timeoutMilliseconds);
                failed=false;
            } finally { RecordWorkerSpan("ManagedOutputCapture.CompleteCapture",since,failed); }
        }
        private void CompleteCaptureMeasured(int timeoutMilliseconds) {
            if(timeoutMilliseconds<0 || timeoutMilliseconds>10000)throw new ArgumentOutOfRangeException("timeoutMilliseconds");
            // No automatic cancellation, kill, reader restart or payload replay.
            // Process/reader waits are finite; filesystem release calls can still
            // block in the OS and are not represented as deadline guarantees.
            var clock=Stopwatch.StartNew();bool entered=false;
            try {
                entered=Monitor.TryEnter(gate,timeoutMilliseconds);
                if(!entered)throw new TimeoutException("Managed capture setup/cleanup is busy; ownership retained.");
                if(IsReleased)return;
                if(!startAttempted)throw new InvalidOperationException("Managed capture start has not been attempted.");
                if(process!=null && !process.HasExited && !process.WaitForExit(Remaining(clock,timeoutMilliseconds)))
                    throw new TimeoutException("Managed capture process exit is unconfirmed; ownership retained.");
                Join(outputThread,clock,timeoutMilliseconds);Join(errorThread,clock,timeoutMilliseconds);
                outputThread=null;errorThread=null;
                Exception primary=null;var secondary=new List<Exception>();
                lock(outputGate) {
                    // A failed line/flush is never retried. Production's direct
                    // unbuffered file writer has no pending payload to replay.
                    if(writer!=null && !flushAttempted && Thread.VolatileRead(ref writeFaulted)==0) {
                        flushAttempted=true;CleanupStep(delegate(){writer.Flush();},"flush",ref primary,secondary);
                    }
                    if(writer!=null)CleanupStep(delegate(){writer.Dispose();writer=null;},"dispose",ref primary,secondary);
                }
                if(output!=null)CleanupStep(delegate(){output.Dispose();output=null;},"dispose",ref primary,secondary);
                if(error!=null)CleanupStep(delegate(){error.Dispose();error=null;},"dispose",ref primary,secondary);
                if(writer==null && output==null && error==null)Interlocked.Exchange(ref released,1);
                if(primary!=null) {
                    // Private errors retain original provenance; safe health
                    // carries only categories. Released resources are not redone
                    // on an explicit retry after a partially returned cleanup.
                    primary.Data["Ecc.ManagedCaptureCleanupSecondary"]=secondary.ToArray();
                    primary.Data["Ecc.ManagedCaptureReleased"]=IsReleased;
                    ExceptionDispatchInfo.Capture(primary).Throw();
                }
            }finally{if(entered)Monitor.Exit(gate);}
        }
    }
}
