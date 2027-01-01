using System;
using System.IO;
using System.Threading;
using System.Collections.Concurrent;

public class HyFixture {
    public static int Main(string[] args) {
        var mode=Environment.GetEnvironmentVariable("ECC_FIXTURE_MODE");
        string dir=Environment.CurrentDirectory;
        foreach(var key in new[]{"TEMP","TMP","TMPDIR"})
            if(!dir.Equals(Environment.GetEnvironmentVariable(key),StringComparison.OrdinalIgnoreCase))return 14;
        File.WriteAllText("started-"+System.Diagnostics.Process.GetCurrentProcess().Id,"");
        if(args[0]=="-version" || args[0]=="-check-update"){Console.WriteLine("1.2.3");return 0;}
        if(args[0]!="-print-version")return 20;
        const string file=".hytale-downloader-credentials.json";
        Console.Error.WriteLine("private-fixture-value");
        if(mode=="renew" && File.Exists(file))return 25;
        if(mode=="rotate" && !File.Exists(file))return 26;
        if(mode!="read" && mode!="missing"){
            File.WriteAllText(file,mode=="empty" ? "{}" : mode=="array" ? "[]" :
                mode=="blank" ? "{\"refresh_token\":\" \"}" :
                "{\"refresh_token\":\"private-fixture-value-"+mode+"\"}");
        }
        if(mode=="fail"){Console.Error.WriteLine("invalid_grant");return 3;}
        if(mode=="interrupt"){File.WriteAllText("interrupt-ready","");Thread.Sleep(5000);}
        if(mode!="no-version")Console.WriteLine("2026.12.29-fixture");
        return 0;
    }
}

public class HyOperation {
    public bool IsCancellationRequested;
    public string CancelStage;
    public string CancelOnMarker;
    public void Report(string name,long done,long count){
        if(name==CancelStage)IsCancellationRequested=true;
    }
    public void ThrowIfCancellationRequested(){
        if(CancelOnMarker!=null && Directory.GetFiles(CancelOnMarker,"interrupt-ready",SearchOption.AllDirectories).Length>0)
            IsCancellationRequested=true;
        if(IsCancellationRequested)throw new OperationCanceledException();
    }
    public void TraceDecision(string name,long count){}
}

public class HyWatch : IDisposable {
    readonly FileSystemWatcher watcher;
    public readonly ConcurrentQueue<string> Events=new ConcurrentQueue<string>();
    public bool Overflow;
    public HyWatch(string path){
        watcher=new FileSystemWatcher(path){IncludeSubdirectories=true,InternalBufferSize=65536,
            NotifyFilter=NotifyFilters.FileName|NotifyFilters.DirectoryName|NotifyFilters.LastWrite|NotifyFilters.Size};
        watcher.Created+=Record;
        watcher.Deleted+=Record;
        watcher.Changed+=Record;
        watcher.Renamed+=(s,e)=>{Record(s,e);Events.Enqueue("RenamedFrom|"+e.OldName);};
        watcher.Error+=(s,e)=>Overflow=true;
        watcher.EnableRaisingEvents=true;
    }
    void Record(object sender,FileSystemEventArgs e){Events.Enqueue(e.ChangeType+"|"+e.Name);}
    public void Dispose(){watcher.Dispose();}
}
