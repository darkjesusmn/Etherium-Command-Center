using System;
using System.IO;
using System.Threading;

namespace Ecc {
    // A timed-out caller must still join this write before releasing lifecycle ownership.
    // It never closes the application's stdin writer or attempts to abort a managed thread.
    public sealed class PzCommandWrite {
        private readonly Thread thread;
        private volatile bool finished;
        private string errorType = "";
        public PzCommandWrite(TextWriter writer, string command) {
            if (writer == null || String.IsNullOrEmpty(command) || command.Length > 1024 || command.IndexOfAny(new char[] { '\r', '\n' }) >= 0)
                throw new ArgumentException("Owned writer and one bounded command line required.");
            thread = new Thread(delegate() {
                try { lock (writer) { writer.WriteLine(command); writer.Flush(); } }
                catch (Exception error) { errorType = error.GetType().FullName; }
                finally { finished = true; }
            });
            thread.Name = "ECC PZ owned command write"; thread.IsBackground = true; thread.Start();
        }
        public bool Finished { get { return finished && !thread.IsAlive; } }
        public string ErrorType { get { if (!Finished) throw new InvalidOperationException("Command write is still owned."); return errorType; } }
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
        public bool Join(int milliseconds) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=JoinMeasured(milliseconds);
                failed=value && errorType.Length!=0;
                return value;
            } finally { RecordWorkerSpan("PzCommandWrite.Join",since,failed); }
        }
        private bool JoinMeasured(int milliseconds) {
            if (milliseconds < 0 || milliseconds > 1000) throw new ArgumentOutOfRangeException("milliseconds");
            return thread.Join(milliseconds);
        }
        public void WaitForRelease() { thread.Join(); }
    }
}
