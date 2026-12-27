using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    // Owned by the tail worker. Opens a handle only during Read; never touches UI.
    public sealed class BoundedLogReader {
        [StructLayout(LayoutKind.Sequential)] struct Stamp { public uint Low, High; }
        [StructLayout(LayoutKind.Sequential)] struct FileInformation {
            public uint Attributes; public Stamp Creation, Access, Write;
            public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
        }
        [DllImport("kernel32.dll", SetLastError=true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        static extern bool GetFileInformationByHandle(SafeFileHandle file, out FileInformation info);
        readonly string path;
        readonly bool anchor;
        readonly int maxLineChars;
        readonly bool strictEncoding;
        long recoveredEncodingBytes;
        // Some Windows Java/mod writers mix legacy bytes into otherwise valid
        // UTF-8. Recover only undecodable bytes; never reinterpret good UTF-8 or
        // skip the rest of a chunk. BOM-tagged Unicode uses replacement instead.
        sealed class RecoveryFallback : DecoderFallback {
            readonly bool legacy;readonly Action<int> recovered;
            public RecoveryFallback(bool legacy,Action<int> recovered){this.legacy=legacy;this.recovered=recovered;}
            public override int MaxCharCount {get{return 4;}}
            public override DecoderFallbackBuffer CreateFallbackBuffer(){return new RecoveryBuffer(legacy,recovered);}
        }
        sealed class RecoveryBuffer : DecoderFallbackBuffer {
            readonly bool legacy;readonly Action<int> recovered;string text="";int index;
            public RecoveryBuffer(bool legacy,Action<int> recovered){this.legacy=legacy;this.recovered=recovered;}
            public override bool Fallback(byte[] bytes,int offset){
                if(Remaining>0)throw new InvalidOperationException("Decoder fallback was not consumed.");
                text=legacy?Encoding.GetEncoding(1252).GetString(bytes):"\uFFFD";index=0;recovered(bytes.Length);return true;
            }
            public override char GetNextChar(){return index<text.Length?text[index++]:'\0';}
            public override bool MovePrevious(){if(index==0)return false;index--;return true;}
            public override int Remaining {get{return text.Length-index;}}
            public override void Reset(){text="";index=0;base.Reset();}
        }
        readonly StringBuilder partial = new StringBuilder();
        Decoder decoder;
        string identity = "", pending = "", fault = "";
        int pendingIndex;
        long position, length;
        bool afterCr, skipInitialPartial;
        public BoundedLogReader(string file, bool anchorAtEnd, int lineLimit) : this(file,anchorAtEnd,lineLimit,false) { }
        public BoundedLogReader(string file, bool anchorAtEnd, int lineLimit,bool strictEncoding) {
            if(!Path.IsPathRooted(file) || lineLimit < 1) throw new ArgumentException("Invalid log reader configuration.");
            path=file; anchor=anchorAtEnd; maxLineChars=lineLimit;this.strictEncoding=strictEncoding;
            // The first Reset selects the file encoding and fallback before decoding.
            decoder=Encoding.UTF8.GetDecoder();
            ResetReason="";
        }
        public long RecoveredEncodingBytes {get{return recoveredEncodingBytes;}}
        public int LastReadRecoveredEncodingBytes {get;private set;}
        public long Position { get { return position; } }
        public long BacklogBytes { get { return Math.Max(0,length-position); } }
        public int BufferedChars { get { return partial.Length+pending.Length-pendingIndex; } }
        public int LastReadBytes { get; private set; }
        // Body bytes returned by stream.Read versus bytes committed to the
        // decoder/cursor. A throwing read may have additional unknown effects.
        public int LastReadInputBytes { get; private set; }
        public int LastReadRestoredLines { get; private set; }
        public string ResetReason { get; private set; }
        public long InterruptedBacklogBytes { get; private set; }
        public int InterruptedBufferedChars { get; private set; }
        public string Error { get { return fault; } }
        void Reset(FileStream stream, string key, bool first) {
            byte[] head=new byte[4]; stream.Position=0;
            int n=stream.Read(head,0,head.Length), preamble=0;
            Encoding encoding=new UTF8Encoding(false,true);
            if(n>=3 && head[0]==239 && head[1]==187 && head[2]==191){preamble=3;}
            else if(n>=4 && head[0]==255 && head[1]==254 && head[2]==0 && head[3]==0){encoding=new UTF32Encoding(false,true,true);preamble=4;}
            else if(n>=4 && head[0]==0 && head[1]==0 && head[2]==254 && head[3]==255){encoding=new UTF32Encoding(true,true,true);preamble=4;}
            else if(n>=2 && head[0]==255 && head[1]==254){encoding=new UnicodeEncoding(false,true,true);preamble=2;}
            else if(n>=2 && head[0]==254 && head[1]==255){encoding=new UnicodeEncoding(true,true,true);preamble=2;}
            if(!strictEncoding){
                encoding=(Encoding)encoding.Clone();
                encoding.DecoderFallback=new RecoveryFallback(preamble==0,count=>recoveredEncodingBytes+=count);
            }
            decoder=encoding.GetDecoder(); identity=key; partial.Clear();pending="";pendingIndex=0;fault="";afterCr=false;
            position=first && anchor ? stream.Length : preamble;
            skipInitialPartial=false;
            // Existing history belongs to the history loader, not the live feed.
            if(first && anchor && position>preamble){
                int width=encoding is UTF32Encoding ? 4 : encoding is UnicodeEncoding ? 2 : 1;
                skipInitialPartial=true;
                if((position-preamble)%width==0 && position>=width){
                    stream.Position=position-width;byte[] end=new byte[width];int count=stream.Read(end,0,width);
                    byte[] lf=encoding.GetBytes("\n"),cr=encoding.GetBytes("\r");bool isLf=count==width,isCr=isLf;
                    for(int i=0;i<count;i++){isLf&=end[i]==lf[i];isCr&=end[i]==cr[i];}
                    skipInitialPartial=!(isLf||isCr);
                }
                if(skipInitialPartial){
                    // Resume on an encoding boundary even if the writer stopped
                    // partway through a character when capture first attached.
                    if(width==1){
                        long start=Math.Max(preamble,position-4);stream.Position=start;
                        byte[] tail=new byte[(int)(position-start)];int count=stream.Read(tail,0,tail.Length);int i=0;
                        while(i<count && (tail[i]&192)==128)i++;
                        if(i<count)position=start+i;
                    }else{
                        position=preamble+((position-preamble)/width)*width;
                        if(width==2 && position-preamble>=2)position-=2;
                    }
                }
            }
        }
        void Consume(List<string> lines, int maxLines) {
            while(pendingIndex<pending.Length && lines.Count<maxLines){
                char c=pending[pendingIndex];
                if(c!='\r' && c!='\n' && !skipInitialPartial && partial.Length>=maxLineChars){
                    fault="Log capture paused: a line exceeds "+maxLineChars+" characters. Truncate/replace the file or reload capture after correcting the source.";
                    return;
                }
                pendingIndex++;
                if(c=='\n' && afterCr){afterCr=false;continue;}
                afterCr=c=='\r';
                if(c=='\r' || c=='\n'){
                    if(skipInitialPartial){skipInitialPartial=false;partial.Clear();continue;}
                    if(partial.Length>0){lines.Add(partial.ToString());partial.Clear();}
                }else if(!skipInitialPartial){partial.Append(c);}
            }
            if(pendingIndex==pending.Length){pending="";pendingIndex=0;}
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
        public string[] Read(int maxBytes, int maxLines) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=ReadMeasured(maxBytes, maxLines);
                failed=false;
                return value;
            } finally { RecordWorkerSpan("BoundedLogReader.Read",since,failed); }
        }
        private string[] ReadMeasured(int maxBytes, int maxLines) {
            if(maxBytes<1 || maxBytes>65536 || maxLines<1) throw new ArgumentOutOfRangeException();
            LastReadBytes=0;LastReadInputBytes=0;LastReadRestoredLines=0;LastReadRecoveredEncodingBytes=0;ResetReason="";InterruptedBacklogBytes=0;InterruptedBufferedChars=0;
            var lines=new List<string>();
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete)){
                FileInformation info;
                if(!GetFileInformationByHandle(stream.SafeFileHandle,out info))throw new Win32Exception(Marshal.GetLastWin32Error(),"Log file identity unavailable.");
                string key=info.Volume+"|"+info.IndexHigh+"|"+info.IndexLow+"|"+info.Creation.High+"|"+info.Creation.Low;
                bool first=identity.Length==0;
                long priorBacklog=BacklogBytes;int priorBuffered=BufferedChars;
                length=stream.Length;
                if(first || identity!=key || length<position){
                    ResetReason=first ? "Anchored" : identity!=key ? "Replaced" : "Truncated";
                    if(!first){InterruptedBacklogBytes=priorBacklog;InterruptedBufferedChars=priorBuffered;}
                    Reset(stream,key,first);
                }
                if(fault.Length>0)throw new InvalidDataException(fault);
                // Consume can move complete pending lines into this call's local
                // result before later IO. Snapshot only that bounded text state;
                // a read/cancellation failure must not discard those lines. The
                // decoder and tracked byte cursor have not advanced during IO.
                string savedPending=pending,savedPartial=pending.Length>0?partial.ToString():"";
                int savedIndex=pendingIndex;bool savedAfterCr=afterCr,savedSkip=skipInitialPartial;
                Consume(lines,maxLines);
                if(lines.Count<maxLines && pending.Length==0 && position<length){
                    int size=(int)Math.Min(maxBytes,length-position);
                    byte[] bytes=new byte[size];stream.Position=position;int read=0;
                    try {while(read<size){int n=stream.Read(bytes,read,size-read);if(n==0)break;read+=n;LastReadInputBytes+=n;}}
                    catch {
                        if(savedPending.Length>0){
                            pending=savedPending;pendingIndex=savedIndex;partial.Clear();partial.Append(savedPartial);afterCr=savedAfterCr;skipInitialPartial=savedSkip;
                            LastReadRestoredLines=lines.Count;
                        }
                        // Preserve the original error/cancellation. No bytes from
                        // this failed chunk were committed; retry starts at the
                        // same tracked cursor and rechecks replacement/truncation.
                        throw;
                    }
                    char[] chars=new char[read+4];int usedBytes,usedChars;bool completed;
                    long recoveredBefore=recoveredEncodingBytes;
                    try{decoder.Convert(bytes,0,read,chars,0,chars.Length,false,out usedBytes,out usedChars,out completed);}
                    catch(DecoderFallbackException){
                        fault="Log capture paused: invalid encoded text.";
                        // Consume may already have advanced over complete pending
                        // lines from the previous bounded read. Deliver those once
                        // before surfacing the retained fault on the next call;
                        // the bad byte chunk itself has not been committed. Never
                        // rewind consumed text, replay lines, or claim full continuity.
                        if(lines.Count>0)return lines.ToArray();
                        throw;
                    }
                    finally{LastReadRecoveredEncodingBytes=(int)Math.Min(int.MaxValue,recoveredEncodingBytes-recoveredBefore);}
                    if(usedBytes!=read)throw new InvalidDataException("Bounded log decoder did not consume its input.");
                    position+=read;LastReadBytes=read;pending=new string(chars,0,usedChars);
                    Consume(lines,maxLines);
                }
            }
            return lines.ToArray();
        }
    }
}
