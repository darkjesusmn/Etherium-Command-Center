# Run in fresh pwsh 7.6+ from the desktop project root.
$ErrorActionPreference='Stop'
$files='DesktopTrace','DesktopRecording','DesktopPreferences','DiagnosticExports' | ForEach-Object { "Desktop/Host/$_.cs" }
$source=foreach($file in $files){
    $body=(Get-Content -Raw -LiteralPath $file).Split('namespace Ecc.Desktop;')[1]
    $body.Split('internal sealed partial class DesktopWindow')[0]
}
$source += & "$PSScriptRoot/Test-StorageGuards.ps1"
Add-Type -TypeDefinition (@'
#nullable enable
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Channels;
using System.Threading.Tasks;
namespace Ecc.Desktop;
public static class RecordingHistory {
    static JsonElement Status(DesktopRecording recorder)=>JsonSerializer.SerializeToElement(recorder.Status());
    static void Wait(Func<bool> done,string label){
        if(!SpinWait.SpinUntil(done,5000))throw new Exception(label);
    }
    static void Field(DesktopRecording rec,string key,long value)=>
        typeof(DesktopRecording).GetField(key,System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic)!.SetValue(rec,value);
    public static string Run(string root) {
        Directory.CreateDirectory(root);
        DesktopPreferences.MultiDayBudget=DesktopPreferences.Verbose=false; DesktopPreferences.Recording=DesktopTrace.DebugEnabled=true;
        using var trace=new DesktopTrace(root,true);
        long free=0;
        var rec=new DesktopRecording(root,_=>free);
        var logs=Path.Combine(root,"Logs","Desktop");
        var dir=Path.Combine(logs,"Recordings");
        var ledger=Path.Combine(dir,".ecc-recording.json");
        for(int n=0;n<3;n++){
            Field(rec,"next",0);
            foreach(string level in new[]{"CONTEXT","ERROR","PERF","DEBUG"})DesktopTrace.Log(level,"History","Fixture");
            rec.Sample(new {cpu=n,token=995511,password="CANARY"});
            if(n==0){
                Wait(()=>Status(rec).GetProperty("outcome").GetString()=="Delayed","storage delay");
                Interlocked.Exchange(ref free,1L<<30);
                rec.Retry();
            }
            Wait(()=>Status(rec).GetProperty("written").GetInt64()==n+1,Status(rec).ToString());
            if(n==0)Field(rec,"retained",1L<<30);

        }
        if(!Directory.Exists(Path.Combine(logs,"RecordingArchive")))throw new Exception("rotation");
        string checkpoint=File.ReadAllText(ledger);
        DesktopPreferences.Recording=false;
        rec.Finish().GetAwaiter().GetResult();
        long events=0,bytes=0,samples=0;
        foreach(string file in Directory.GetFiles(logs,"Performance-*.jsonl",SearchOption.AllDirectories)){
            bytes+=new FileInfo(file).Length;
            foreach(string line in File.ReadLines(file)){
                if(line.Contains("995511")||line.Contains("CANARY"))throw new Exception("secret");
                using var doc=JsonDocument.Parse(line);
                events+=doc.RootElement.GetProperty("journal.events").GetArrayLength();
                samples++;
            }
        }
        void Check(DesktopRecording recorder,string outcome){
            var status=Status(recorder);
            var history=status.GetProperty("history");
            if(history.GetArrayLength()!=1||events<12||history[0].GetProperty("eventCount").GetInt64()!=events||
                history[0].GetProperty("bytesWritten").GetInt64()!=bytes||history[0].GetProperty("written").GetInt64()!=samples||
                status.GetProperty("outcome").GetString()!=outcome)throw new Exception(status.ToString());
        }
        Check(rec,"Stopped");
        File.WriteAllText(ledger,checkpoint);
        for(int i=0;i<2;i++){
            var restart=new DesktopRecording(root);
            restart.Finish().GetAwaiter().GetResult();
            Check(restart,"Interrupted");
        }
        DesktopPreferences.Recording=true;
        var failed=new DesktopRecording(root,_=>throw new UnauthorizedAccessException("CANARY"));
        failed.Sample(new {cpu=10});
        Wait(()=>Status(failed).GetProperty("outcome").GetString()=="Failed","permissions failure");
        var error=Status(failed).GetProperty("message").GetString()!;
        if(error.Contains("CANARY")||!error.Contains("Access denied"))throw new Exception("safe cause");
        failed.Finish().GetAwaiter().GetResult();
        if(Status(failed).GetProperty("history").GetArrayLength()!=2)throw new Exception("failed history");
        int attempt=0;
        var retry=new DesktopRecording(root,_=>1L<<30,output=>{
            if(++attempt==1)throw new IOException("CANARY",unchecked((int)0x80070070));
            if(attempt==2)throw new IOException("CANARY");
            output.Flush(true);
        });
        retry.Sample(new {cpu=55});
        Wait(()=>Status(retry).GetProperty("message").GetString()!.Contains("Disk full"),"disk full");
        retry.Retry();
        Wait(()=>Status(retry).GetProperty("message").GetString()!.Contains("Flush failed"),"flush failure");
        if(Status(retry).GetProperty("bytesWritten").GetInt64()!=0)throw new Exception("preflush count");
        retry.Retry();
        Wait(()=>Status(retry).GetProperty("written").GetInt64()==1,"flush retry");
        DesktopPreferences.Recording=false;
        retry.Finish().GetAwaiter().GetResult();
        var latest=Status(retry).GetProperty("history")[0];
        var target=Path.Combine(root,latest.GetProperty("destination").GetString()!);
        if(File.ReadLines(target).Count(line=>line.Contains("\"cpu\":55"))!=1||
            new FileInfo(target).Length!=latest.GetProperty("bytesWritten").GetInt64())throw new Exception("duplicate append");
        return JsonSerializer.Serialize(new {events,bytes,samples,rotation=true,recoveredTwice=true,accessDenied=true,diskFull=true,flushRetry=true});
    }
}
'@ + [Environment]::NewLine + ($source -join [Environment]::NewLine))
$root=Join-Path (Resolve-Path Desktop/Host/obj) ("recording-"+[guid]::NewGuid().ToString('N'))
[Ecc.Desktop.RecordingHistory]::Run($root)
