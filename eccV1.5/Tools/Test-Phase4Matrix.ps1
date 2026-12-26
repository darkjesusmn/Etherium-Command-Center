param([string]$Run)
$ErrorActionPreference='Stop'
Set-Location (Split-Path $PSScriptRoot)
# Reuse the host-only source selection and imports of the recording history fixture.
$fixture=Get-Content Desktop/Test-RecordingHistory.ps1 -Raw
$header=$fixture.Substring($fixture.IndexOf('#nullable enable')).Split('public static class RecordingHistory')[0]
$source=foreach($name in 'DesktopTrace','DesktopRecording','DesktopPreferences','DiagnosticExports'){
    $body=(Get-Content "Desktop/Host/$name.cs" -Raw).Split('namespace Ecc.Desktop;')[1]
    $body.Split('internal sealed partial class DesktopWindow')[0]
}
Add-Type -TypeDefinition ($header+@"
public static class MatrixRecorder {
    public static void Run(string root) {
        Directory.CreateDirectory(root);
        DesktopPreferences.MultiDayBudget=DesktopPreferences.Verbose=false;
        using var trace=new DesktopTrace(root,true);
        DesktopRecording? rec=null;
        Console.WriteLine("ready");
        string? line;
        while((line=Console.ReadLine())!=null){
            var args=line.Split(' ');
            switch(args[0]){
                case "start":
                    DesktopPreferences.Recording=args[1]=="true";
                    rec=new DesktopRecording(Directory.CreateDirectory(Path.Combine(root,Guid.NewGuid().ToString("N"))).FullName,_=>1L<<30);
                    Console.WriteLine("started");
                    break;
                case "sample":
                    rec!.Sample(JsonSerializer.Deserialize<JsonElement>(args[1]));
                    Console.WriteLine("sampled");
                    break;
                case "end":
                    DesktopPreferences.Recording=false;
                    rec!.Finish().GetAwaiter().GetResult();
                    Console.WriteLine(JsonSerializer.Serialize(rec.Status()));
                    break;
                case "memory":
                    Console.WriteLine(JsonSerializer.Serialize(args.Skip(1).Select(id=>{
                        try{using var p=Process.GetProcessById(int.Parse(id));
                            return new {p.Id,p.WorkingSet64,p.PrivateMemorySize64,ms=p.TotalProcessorTime.TotalMilliseconds};}
                        catch(ArgumentException){return null;}
                    })));
                    break;
            }
        }
    }
}
"@ + [Environment]::NewLine + ($source -join [Environment]::NewLine))
[Ecc.Desktop.MatrixRecorder]::Run($Run)
