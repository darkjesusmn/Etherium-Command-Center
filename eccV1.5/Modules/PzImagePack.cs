// PZ texture-pack v0/v1 reader. Format reference:
// https://github.com/ScottyThePilot/pz-pack (page/entry layout).
// Uses Windows .NET only; extracts Item_ sprites, preserving transparent padding.
using System;
using System.IO;
using System.Text;
using System.Drawing;
using System.Drawing.Imaging;
using System.Collections.Generic;
using System.Collections;
using System.Diagnostics;

namespace EccGameImages {
    public static class PackReader {
        // One scalar observation per extraction. No paths/names/pixels, callbacks,
        // cancellation claims or per-sprite events leave the decoder.
        sealed class Observation {
            internal readonly string Id=Guid.NewGuid().ToString("N");
            internal readonly Stopwatch Clock=Stopwatch.StartNew();
            internal string Phase="prepare",FailurePhase="none",Failure="none",FinalFailurePhase="none",FinalFailure="none",Format="unknown";
            internal Exception FirstError;
            internal long? InputBytes,PagesDeclared;
            internal long PagesStarted,PagesScanned,PagesCompleted,PagesSkipped,DecodeAttempts,DecodeReturns,SpritesDeclared,SpritesParsed,ItemsSelected,WriteAttempts,WriteReturns,EncodedBytes,SkippedBytes,Acquired,CloseAttempts,CloseReturns,CloseFailures;
            internal readonly Dictionary<string,long> Ticks=new Dictionary<string,long>();
            long last=Stopwatch.GetTimestamp();
            internal void At(string phase) {long now=Stopwatch.GetTimestamp(),prior;Ticks.TryGetValue(Phase,out prior);Ticks[Phase]=prior+Math.Max(0,now-last);last=now;Phase=phase;}
            internal static string Kind(Exception error) {return error is EndOfStreamException?"eof":error is InvalidDataException?"invalid_data":error is UnauthorizedAccessException?"access":error is IOException?"io":error is ArgumentException?"argument":"other";}
            internal void First(Exception error,string phase) {if(FirstError!=null)return;FirstError=error;FailurePhase=phase;Failure=Kind(error);}
            internal void Publish(IDictionary target,bool returned,int written) {
                At(returned?"complete":Phase);Clock.Stop();
                try {
                    var work=AppDomain.CurrentDomain.GetData("Ecc.WorkerTiming") as Hashtable;
                    if(work!=null)lock(work.SyncRoot){
                        const string key="PackReader.Extract";
                        var timing=work[key] as Hashtable;
                        if(timing==null)work[key]=timing=new Hashtable();
                        timing["calls"]=Convert.ToInt32(timing["calls"])+1;
                        timing["errors"]=Convert.ToInt32(timing["errors"])+(returned?0:1);
                        timing["ms"]=Convert.ToDouble(timing["ms"])+Clock.Elapsed.TotalMilliseconds;
                    }
                }catch(Exception){ /* A failed diagnostic must not discard the decoder receipt. */ }
                var row=new Hashtable {{"id",Id},{"format",Format},{"outcome",returned?"returned":"failed"},{"phase",Phase},{"failurePhase",FailurePhase},{"failure",Failure},{"finalFailurePhase",FinalFailurePhase},{"finalFailure",FinalFailure},
                    {"inputBytes",InputBytes},{"pagesDeclared",PagesDeclared},{"pagesStarted",PagesStarted},{"pagesScanned",PagesScanned},{"pagesCompleted",PagesCompleted},{"pagesSkipped",PagesSkipped},{"decodeAttempts",DecodeAttempts},{"decodeReturns",DecodeReturns},
                    {"spritesDeclared",SpritesDeclared},{"spritesParsed",SpritesParsed},{"itemsSelected",ItemsSelected},{"writeAttempts",WriteAttempts},{"writeReturns",WriteReturns},{"returnedWritten",returned?(object)written:null},
                    {"encodedBytesReturned",EncodedBytes},{"encodedBytesSkipped",SkippedBytes},{"resourcesAcquired",Acquired},{"closeAttempts",CloseAttempts},{"closeReturns",CloseReturns},{"closeFailures",CloseFailures},
                    {"elapsedMs",Clock.Elapsed.TotalMilliseconds},{"observedUtc",DateTime.UtcNow.ToString("o")},{"cancellationObservedInsideDecoder",false},{"nativeReleaseVerified",false},{"sourceCoverageVerified",false}};
                foreach(string name in new[]{"prepare","open","scan","decode","validate","draw","write","close"}){long ticks;Ticks.TryGetValue(name,out ticks);row[name+"Ms"]=ticks*1000.0/Stopwatch.Frequency;}
                try{if(target!=null){target.Clear();foreach(DictionaryEntry pair in row)target[pair.Key]=pair.Value;}}catch{}
                try{if(FirstError!=null)FirstError.Data["Ecc.PackExtraction"]=row;}catch{}
            }
        }
        // Value-type lease preserves nested using order and original throwing
        // Dispose behavior. It records returned close calls, not native release.
        struct Lease:IDisposable {
            readonly IDisposable value;readonly Observation observation;
            internal Lease(IDisposable value,Observation observation) {this.value=value;this.observation=observation;observation.Acquired++;}
            public void Dispose() {
                string previous=observation.Phase;observation.At("close");observation.CloseAttempts++;
                try{value.Dispose();observation.CloseReturns++;}
                catch(Exception error){observation.CloseFailures++;observation.First(error,"close");observation.FinalFailurePhase="close";observation.FinalFailure=Observation.Kind(error);throw;}
                finally{observation.At(previous);}
            }
        }
        static int Count(BinaryReader r, int max) {
            int n = r.ReadInt32();
            if (n < 0 || n > max) throw new InvalidDataException("Invalid pack length/count.");
            return n;
        }
        static byte[] Bytes(BinaryReader r, int n) {
            byte[] b = r.ReadBytes(n);
            if (b.Length != n) throw new EndOfStreamException();
            return b;
        }
        static string Text(BinaryReader r) { return Encoding.UTF8.GetString(Bytes(r, Count(r, 4096))); }
        sealed class Sprite { public string Name; public int X,Y,W,H,OX,OY,TW,TH; }
        public static int Extract(string input, string output) {
            return Extract(input,output,null);
        }
        public static int Extract(string input, string output,IDictionary receipt) {
            return ExtractSelected(input,output,receipt,null);
        }
        public static int ExtractSelected(string input,string output,IDictionary receipt,string[] names) {
            var selected=names==null?null:new HashSet<string>(names,StringComparer.OrdinalIgnoreCase);
            var observation=new Observation();bool returned=false;
            int written = 0;
            Exception finalError=null;
            try{
            Directory.CreateDirectory(output);observation.At("open");
            var r = new BinaryReader(File.OpenRead(input));
            using (var readerLease=new Lease(r,observation)) {try{
                try{observation.InputBytes=r.BaseStream.Length;}catch{}
                observation.At("scan");
                bool modern = Encoding.ASCII.GetString(Bytes(r,4)) == "PZPK";
                observation.Format=modern?"modern_unverified":"v0";
                if (modern) { if (r.ReadInt32() != 1) throw new InvalidDataException("Unsupported PZ pack version.");observation.Format="v1"; }
                else r.BaseStream.Position = 0;
                int pages = Count(r, 100000);
                observation.PagesDeclared=pages;
                for (int p=0; p<pages; p++) {
                    observation.At("scan");observation.PagesStarted++;
                    Text(r);
                    int count = Count(r, 1000000); r.ReadInt32();
                    observation.SpritesDeclared+=count;
                    var sprites = new List<Sprite>();
                    for (int i=0;i<count;i++) {
                        var s = new Sprite { Name=Text(r), X=r.ReadInt32(), Y=r.ReadInt32(), W=r.ReadInt32(), H=r.ReadInt32(), OX=r.ReadInt32(), OY=r.ReadInt32(), TW=r.ReadInt32(), TH=r.ReadInt32() };
                        observation.SpritesParsed++;
                        if (selected==null ? s.Name.StartsWith("Item_", StringComparison.OrdinalIgnoreCase) :
                            selected.Contains(s.Name) && System.Text.RegularExpressions.Regex.IsMatch(s.Name,@"^[a-zA-Z0-9_.-]+$")) sprites.Add(s);
                    }
                    observation.PagesScanned++;observation.ItemsSelected+=sprites.Count;
                    byte[] png;
                    if (modern) {
                        int length=Count(r, 268435456);
                        if (sprites.Count==0) {
                            if (r.BaseStream.Length-r.BaseStream.Position<length) throw new EndOfStreamException();
                            r.BaseStream.Seek(length,SeekOrigin.Current);observation.SkippedBytes+=length;observation.PagesSkipped++;observation.PagesCompleted++;continue;
                        }
                        png = Bytes(r, length);
                        observation.EncodedBytes+=png.Length;
                    }
                    else {
                        var buffer=new MemoryStream();
                        using (var bufferLease=new Lease(buffer,observation)) {try{
                            uint last = 0;
                            while (true) {
                                byte b=r.ReadByte(); buffer.WriteByte(b); last=(last>>8)|((uint)b<<24);
                                if (last==0xDEADBEEF) break;
                                if (buffer.Length>268435456) throw new InvalidDataException("Pack image too large.");
                            }
                            buffer.SetLength(buffer.Length-4); png=buffer.ToArray();
                            observation.EncodedBytes+=png.Length;
                        }catch(Exception error){observation.First(error,observation.Phase);throw;}}
                    }
                    if (sprites.Count==0) {observation.PagesSkipped++;observation.PagesCompleted++;continue;}
                    var ms=new MemoryStream(png);
                    using (var decodeBufferLease=new Lease(ms,observation)) {try{
                    observation.At("decode");observation.DecodeAttempts++;
                    var atlas=Image.FromStream(ms,true,true);observation.DecodeReturns++;
                    using (var atlasLease=new Lease(atlas,observation)) {try{
                        foreach (var s in sprites) {
                            observation.At("validate");
                            if (s.W<=0 || s.H<=0 || s.TW<=0 || s.TH<=0 || s.TW>4096 || s.TH>4096 || s.X<0 || s.Y<0 || s.OX<0 || s.OY<0 || (long)s.X+s.W>atlas.Width || (long)s.Y+s.H>atlas.Height || (long)s.OX+s.W>s.TW || (long)s.OY+s.H>s.TH) throw new InvalidDataException("Invalid sprite rectangle.");
                            string name=s.Name;
                            foreach(char c in Path.GetInvalidFileNameChars()) name=name.Replace(c,'_');
                            // A world tile's placement offsets are for the map. Center its
                            // packed rectangle in a square when exporting a catalog preview.
                            bool tile=selected!=null&&!s.Name.StartsWith("Item_",StringComparison.OrdinalIgnoreCase);
                            int side=Math.Max(s.W,s.H);
                            var bounds=tile?new Rectangle((side-s.W)/2,(side-s.H)/2,s.W,s.H):new Rectangle(s.OX,s.OY,s.W,s.H);
                            observation.At("draw");var bitmap=new Bitmap(tile?side:s.TW,tile?side:s.TH,PixelFormat.Format32bppArgb);
                            using(var bitmapLease=new Lease(bitmap,observation)) {try{
                                var g=Graphics.FromImage(bitmap);
                                using(var graphicsLease=new Lease(g,observation)) {try{
                                    g.CompositingMode=System.Drawing.Drawing2D.CompositingMode.SourceCopy;
                                    g.DrawImage(atlas,bounds,s.X,s.Y,s.W,s.H,GraphicsUnit.Pixel);
                                }catch(Exception error){observation.First(error,observation.Phase);throw;}}
                                observation.At("write");observation.WriteAttempts++;
                                bitmap.Save(Path.Combine(output,name+".png"),ImageFormat.Png);
                                observation.WriteReturns++;
                            }catch(Exception error){observation.First(error,observation.Phase);throw;}}
                            written++;
                        }
                    }catch(Exception error){observation.First(error,observation.Phase);throw;}}
                    }catch(Exception error){observation.First(error,observation.Phase);throw;}}
                    observation.PagesCompleted++;
                }
            }catch(Exception error){observation.First(error,observation.Phase);throw;}}
            observation.At("complete");returned=true;
            return written;
            }catch(Exception error){finalError=error;observation.First(error,observation.Phase);if(observation.FinalFailurePhase=="none"){observation.FinalFailurePhase=observation.Phase;observation.FinalFailure=Observation.Kind(error);}throw;}
            finally{
                observation.Publish(receipt,returned,written);
                // A later throwing Dispose may mask an earlier body failure in
                // nested using semantics. Keep that original cause privately.
                try{if(finalError!=null&&observation.FirstError!=null&&!Object.ReferenceEquals(finalError,observation.FirstError)){
                    finalError.Data["Ecc.PackOriginalFailure"]=observation.FirstError;
                    finalError.Data["Ecc.PackExtraction"]=observation.FirstError.Data["Ecc.PackExtraction"];
                }}catch{}
            }
        }
    }
}
