using System.Diagnostics;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

// Read-only fallback. Neither log content nor a reused PID can authorize a command.
internal sealed partial class ServerChannel
{
    private sealed record Launch(string Prefix,int Pid,long Started,string? Log);
    private volatile Launch[] observedLaunches=[];
    private long lastWorkerSnapshot;
    private readonly Dictionary<string,string> stopProgress=new();
    private void RememberLaunches(JsonElement rows)
    {
        var next=new List<Launch>();
        foreach(var row in rows.EnumerateArray()){
            if(!row.TryGetProperty("prefix",out var name)||name.GetString() is not string key)continue;
            if(row.TryGetProperty("shutdown",out var stop)&&stop.TryGetProperty("phase",out var phase)){
                var detail=phase.GetString() switch{
                    "saving"=>"Waiting before sending the stop command.",
                    "waiting"=>"Waiting for the game, backups and launcher to exit.",
                    "timeout"=>"Exit timed out. Check the game log and launcher console.",
                    _=>"Exit unconfirmed. Check the game log and launcher console."
                };
                if(!stopProgress.TryGetValue(key,out var previous)||previous!=detail){
                    stopProgress[key]=detail;
                    DesktopTrace.Log("CONTEXT","Server Control · Shutdown ["+key+"]",detail);
                }
            }else stopProgress.Remove(key);
            if(!row.TryGetProperty("pid",out var id)||!id.TryGetInt32(out int pid)||pid<=0||
               !row.TryGetProperty("started",out var born)||!born.TryGetInt64(out long start)||start<=0){
                // Unknown is not proof of exit. Keep the last identity for shutdown review.
                if(observedLaunches.FirstOrDefault(x=>x.Prefix==key) is {} old)next.Add(old);
                continue;
            }
            next.Add(new(key,pid,start,row.TryGetProperty("observationPath",out var path)?path.GetString():null));
        }
        observedLaunches=next.ToArray();
        if(stopProgress.Count!=0)
            foreach(var key in stopProgress.Keys.Where(k=>!next.Any(n=>n.Prefix==k)).ToArray())stopProgress.Remove(key);
        Interlocked.Exchange(ref lastWorkerSnapshot,Environment.TickCount64);
    }

    private static bool StillPresent(Launch launch)
    {
        try{
            using var process=Process.GetProcessById(launch.Pid);
            return !process.HasExited && new DateTimeOffset(process.StartTime).ToUnixTimeMilliseconds()==launch.Started;
        }catch(ArgumentException){return false;}
    }
    internal Task<string[]> CheckLastProcesses()=>Task.Run(()=>{
        var unresolved=new List<string>();
        foreach(var launch in observedLaunches){
            try{if(StillPresent(launch))unresolved.Add($"{launch.Prefix} (PID {launch.Pid})");}
            catch(Exception ex){
                unresolved.Add($"{launch.Prefix} (identity unavailable)");
                DesktopTrace.Log("ERROR","Recovery","Windows could not confirm the last server process ("+ex.GetType().Name+").");
            }
        }
        return unresolved.ToArray();
    });

    // Do not relay arbitrary game text through a fallback that has no access to
    // the worker's secret redaction list. Only fixed, advisory milestones leave here.
    internal static string? MinecraftMilestone(string line)
    {
        int header=line.IndexOf("[Server thread/INFO]",StringComparison.Ordinal);
        if(header<0||header>48||line.Contains('<'))return null;
        string body=line[(header+20)..].TrimStart();
        if(body.StartsWith("[",StringComparison.Ordinal)){
            int end=body.IndexOf("]: ",StringComparison.Ordinal);
            if(end<0)return null;
            var source=body[..end];
            if(!source.Contains("DedicatedServer",StringComparison.Ordinal)&&
               !source.EndsWith(".MinecraftServer/",StringComparison.Ordinal))return null;
            body=body[(end+3)..];
        }else if(body.StartsWith(": ",StringComparison.Ordinal))body=body[2..];
        if(body.StartsWith("Done (",StringComparison.Ordinal)&&body.Contains("s)! For help",StringComparison.Ordinal))
            return "Minecraft logged Done. Joining and server control are still unverified.";
        if(body.StartsWith("Preparing level ",StringComparison.Ordinal))return "Minecraft is preparing the world.";
        if(body.StartsWith("Starting minecraft server version ",StringComparison.Ordinal))return "Minecraft started loading the server.";
        if(body.StartsWith("Stopping server",StringComparison.Ordinal)||body.StartsWith("Stopping the server",StringComparison.Ordinal))return "Minecraft reported a shutdown request.";
        if(body.StartsWith("Saving players",StringComparison.Ordinal))return "Minecraft is saving players.";
        if(body.EndsWith("All dimensions are saved",StringComparison.Ordinal))return "Minecraft saved all dimensions. Waiting for process exit.";
        if(body.StartsWith("Saving worlds",StringComparison.Ordinal))return "Minecraft is saving worlds.";
        return null;
    }

    private Task WatchObservations(CoreWebView2 core,Uri home)=>WatchObservations(json=>{
        if(Uri.TryCreate(core.Source,UriKind.Absolute,out var source)&&source.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path))
            core.PostWebMessageAsJson(json);
    });

    private async Task WatchObservations(Action<string> publish)
    {
        var readers=new Dictionary<Launch,Ecc.BoundedLogReader>();
        var errors=new HashSet<Launch>();
        long nextAnchor=0;
        bool wasLost=false;
        while(!shutdown.IsCancellationRequested){
            try{
                await Task.Delay(1500,shutdown);
                var launches=observedLaunches;
                if(launches.Length==0){readers.Clear();errors.Clear();continue;}
                var age=Environment.TickCount64-Interlocked.Read(ref lastWorkerSnapshot);
                var lost=LostWorker||age>6500;
                // Advance to current EOF periodically while the normal worker is healthy.
                // Never replay hours of old output or skip over a gap during a stalled poll.
                bool refresh=!lost&&age<1500&&Environment.TickCount64>=nextAnchor;
                if(refresh)nextAnchor=Environment.TickCount64+10000;
                var clock=Stopwatch.StartNew();
                var json=await Task.Run(()=>{
                    var reports=new List<object>();
                    var current=launches.Where(x=>x.Log!=null).ToHashSet();
                    foreach(var key in readers.Keys.Where(x=>!current.Contains(x)).ToArray())readers.Remove(key);
                    errors.IntersectWith(current);
                    foreach(var launch in current){
                        if(shutdown.IsCancellationRequested)break;
                        try{
                            string file=launch.Log!;
                            if(!lost&&!refresh&&readers.ContainsKey(launch))continue;
                            if(!Path.GetFileName(file).Equals("latest.log",StringComparison.OrdinalIgnoreCase)||
                               !ProfileChannel.IsProfileFolder(Path.GetDirectoryName(file)??"")||!File.Exists(file)||
                               File.GetAttributes(file).HasFlag(FileAttributes.ReparsePoint)||!StillPresent(launch))continue;
                            if(!readers.TryGetValue(launch,out var reader)||refresh){
                                reader=new Ecc.BoundedLogReader(file,true,65536);
                                reader.Read(4096,1);
                                readers[launch]=reader;
                                DesktopTrace.Log("DEBUG","Minecraft observer","Watching new latest.log entries for ["+launch.Prefix+"].");
                                continue;
                            }
                            if(!lost)continue;
                            var lines=reader.Read(65536,512);
                            if(!string.IsNullOrEmpty(reader.Error))throw new IOException();
                            errors.Remove(launch);
                            if(lines.Length==0||!StillPresent(launch))continue;
                            var milestones=lines.Select(MinecraftMilestone).Where(x=>x!=null).Distinct().Take(6).ToArray();
                            if(milestones.Length==0)continue;
                            foreach(var text in milestones){
                                reports.Add(new{prefix=launch.Prefix,level="INFO",text="Read-only log · "+text});
                                DesktopTrace.Log("CONTEXT","Minecraft observer","["+launch.Prefix+"] "+text);
                            }
                        }catch(Exception ex){
                            if(errors.Add(launch))DesktopTrace.Log("ERROR","Minecraft observer","Read-only status unavailable for ["+launch.Prefix+"] ("+ex.GetType().Name+"). No control action was taken.");
                        }
                    }
                    return reports.Count==0?null:JsonSerializer.Serialize(new{type="server.observations",logs=reports});
                },shutdown);
                if(wasLost!=lost||clock.ElapsedMilliseconds>=250)
                    DesktopTrace.Log("PERF","Minecraft observer",lost?"Checking logs independently of server control":"Server status resumed",clock.Elapsed.TotalMilliseconds);
                wasLost=lost;
                if(json!=null&&!shutdown.IsCancellationRequested&&ReferenceEquals(launches,observedLaunches))publish(json);
            }catch(OperationCanceledException) when(shutdown.IsCancellationRequested){return;}
            catch(Exception ex){DesktopTrace.Log("ERROR","Minecraft observer","Could not display read-only observations ("+ex.GetType().Name+").");}
        }
    }
}
