using System;
using System.Collections.Generic;
using System.Text;

namespace Ecc {
    public static class LaunchTokens {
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
        public static string[] Tokenize(string line) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=TokenizeMeasured(line);
                failed=false;
                return value;
            } finally { RecordWorkerSpan("LaunchTokens.Tokenize",since,failed); }
        }
        private static string[] TokenizeMeasured(string line) {
            if(String.IsNullOrWhiteSpace(line))return new string[0];
            var tokens=new List<string>();
            var token=new StringBuilder();
            bool quoted=false;
            int slashes=0;
            foreach(char ch in line) {
                if(Char.IsWhiteSpace(ch) && !quoted) {
                    if(token.Length>0) {tokens.Add(token.ToString());token.Clear();}
                    slashes=0;
                    continue;
                }
                if(ch=='"' && slashes%2==0)quoted=!quoted;
                token.Append(ch);
                slashes=ch=='\\' ? slashes+1 : 0;
            }
            if(token.Length>0)tokens.Add(token.ToString());
            return tokens.ToArray();
        }
    }
}
