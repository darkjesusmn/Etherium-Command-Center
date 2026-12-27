# Run in a fresh pwsh from the project root with the local portable profile types built.
$ErrorActionPreference='Stop'
$root=New-Item -ItemType Directory -Path "$PSScriptRoot/Host/obj/archive-$([guid]::NewGuid())"
New-Item -ItemType Directory "$root/Profiles" | Out-Null
@{Prefix='FIX';FolderPath=$root.FullName;ServerLogPath='latest.log';Password='fixture-value';Executable='fixture.exe'} |
    ConvertTo-Json | Set-Content "$root/Profiles/Test.json" -Encoding utf8NoBOM
$query=@{prefix='FIX';revision=(Get-FileHash "$root/Profiles/Test.json").Hash;from='2026-01-01';through='2026-01-02'}
function Invoke-ArchiveFixture{
    $value=$query | ConvertTo-Json | powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/ServerBridge.ps1" -Root $root.FullName -ArchiveSearch
    if($LASTEXITCODE){throw 'Archive worker rejected the fixture.'}
    $value | ConvertFrom-Json
}
Set-Content "$root/latest.log" "2026-01-01 10:12:10 hello fixture-value`n2025-12-31 00:00:00 excluded`n<unparsed> WARNING"
[IO.File]::SetLastWriteTime("$root/latest.log",[datetime]'2026-01-02')
Rename-Item "$root/latest.log" 'latest.log.1'
Set-Content "$root/latest.log" (('z'*3000000)+"`n2026-01-02 13:00:00 ERROR test`n2026-01-02 13:00:00 ERROR test")
Set-Content "$root/other.log" '2026-01-02 excluded'
$result=Invoke-ArchiveFixture
if(!$result.limited -or $result.rows.Count -ne 4 -or $result.fallback -ne 1 -or
   $result.rows.message -notcontains '<unparsed> WARNING' -or $result.rows.level -notcontains 'WARN' -or
   $result.rows.message -notcontains '2026-01-01 10:12:10 hello [redacted]' -or
   @($result.rows | Where-Object level -eq 'ERROR').Count -ne 2){throw 'Rollover, redaction or range failed.'}
$query.query='warning'
if((Invoke-ArchiveFixture).rows.Count -ne 1){throw 'Search filter failed.'}
$target="$root/latest.log"
$lock=[IO.File]::Open($target,'Open','Read','None')
try{
    $answer=$query | ConvertTo-Json | powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/ServerBridge.ps1" -Root $root.FullName -ArchiveSearch 2>&1
    if(!$LASTEXITCODE -or "$answer" -notmatch 'IOException|another process'){throw 'Search lock not confirmed.'}
}finally{$lock.Dispose()}
if((Invoke-ArchiveFixture).rows.Count -ne 1){throw 'Search retry failed.'}
$src=Get-Content -Raw "$PSScriptRoot/Host/DiagnosticExports.cs"
Add-Type -TypeDefinition (@"
#nullable enable
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
$src
internal static class DesktopTrace { internal static void Log(string level,string label,string message,double? ms=null){} }
public static class ExportFixture{
    public static void Check(string root){
        var dir=Directory.CreateDirectory(Path.Combine(root,"Logs","Desktop","Recordings")).FullName;
        var file=Path.Combine(dir,"Performance-20260101-111111111-"+Guid.NewGuid().ToString("N")+".jsonl");
        using(var writer=new StreamWriter(file)){
            string row=JsonSerializer.Serialize(new{utc=DateTime.UtcNow,cpu=50,text=new string('x',1024)});
            for(int i=0;i<16384;i++)writer.WriteLine(row);
        }
        var exporter=new DiagnosticExports(root);
        var output=Directory.CreateDirectory(Path.Combine(root,"Exports")).FullName;
        var prior=Path.Combine(output,"prior.zip");
        File.WriteAllText(prior,"keep");
        var lease=Path.Combine(dir,".ecc-recording.lock");
        Directory.CreateDirectory(lease);
        try{
            using var unexpected=File.Open(lease,FileMode.OpenOrCreate,FileAccess.ReadWrite);
            throw new Exception("Expected Windows access denial");
        }catch(UnauthorizedAccessException){}
        var denial=JsonSerializer.SerializeToElement(exporter.RunAsync("Private",null,CancellationToken.None).GetAwaiter().GetResult());
        if(denial.GetProperty("ok").GetBoolean())throw new Exception("Access denial");
        Directory.Delete(lease);
        foreach(string op in new[]{"Private","Sanitized"}){
            using var cancel=new CancellationTokenSource();
            long reported=0;
            JsonElement Run(bool interrupt=false)=>JsonSerializer.SerializeToElement(exporter.RunAsync(op,null,interrupt?cancel.Token:CancellationToken.None,
                (bytes,done,total)=>{reported=bytes;if(interrupt&&bytes>0&&done<total)cancel.Cancel();}).GetAwaiter().GetResult());
            if(Run(true).GetProperty("ok").GetBoolean()||!cancel.IsCancellationRequested||reported<=0||reported>=new FileInfo(file).Length)
                throw new Exception("In-flight cancellation failed");
            using(var denied=File.Open(file,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){
                if(Run().GetProperty("ok").GetBoolean())throw new Exception("Exclusive lock");
            }
            var result=Run();
            var path=result.GetProperty("path").GetString()!;
            if(!result.GetProperty("ok").GetBoolean()||reported!=new FileInfo(file).Length||
               Directory.GetFiles(output,"*.partial").Any()||File.ReadAllText(prior)!="keep")throw new Exception("Retry or cleanup");
            if(op=="Private"){
                using var zip=ZipFile.OpenRead(path);
                if(zip.Entries.Single().Length!=reported)throw new Exception("ZIP content");
            }else if(JsonDocument.Parse(File.ReadAllText(path)).RootElement.GetProperty("samples").GetInt32()!=16384)throw new Exception("Summary");
        }
    }
}
"@)
[Ecc.Desktop.ExportFixture]::Check($root.FullName)
'PASS archive bounds, date filter, redaction, rollover, unparsed rows, both exports, in-flight cancellation, lock contention, cleanup and retry'
