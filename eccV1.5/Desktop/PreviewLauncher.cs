using System;
using System.IO;
using System.Diagnostics;
using System.Windows.Forms;

internal static class PreviewLauncher {

    private static readonly string request = Guid.NewGuid().ToString("N");
    private static readonly string parent = ParentRequest();
    private static string ParentRequest() {
        string value = Environment.GetEnvironmentVariable("ECC_UPDATE_REQUEST");
        return value != null && System.Text.RegularExpressions.Regex.IsMatch(value, @"\A[a-f0-9]{32}\z") ? value : "none";
    }
    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern void OutputDebugString(string text);
    private static string stage = "package";
    private static string outcome = "failed";
    private static void WriteStartup(string level, string text) {
        // The worker verifies game ownership before opening the startup journal.
        // The native bootstrap must have no disk fallback if that check fails.
        string line = "["+level+"] PreviewLauncher.cs | request="+request+" parent="+parent+" stage="+stage+
            " attempt=1 target=Start-Preview.ps1 "+text;
        // A windowed release build may have no console. Preserve a diagnostic
        // stream for the debugger without requiring DEBUG or a writable folder.
        try { Console.Error.WriteLine(line); } catch (IOException) { }
        catch (ObjectDisposedException) { }
        OutputDebugString(line+Environment.NewLine);
    }
    [STAThread]
    private static int Main(string[] args) {
        bool smoke = args.Length == 1 && args[0] == "--smoke";
        var clock = Stopwatch.StartNew();
        try {
            string folder = AppDomain.CurrentDomain.BaseDirectory;
            if (folder.StartsWith(@"\\")) throw new InvalidOperationException("Open ECC from a local Windows drive.");
            var location = new DirectoryInfo(folder);
            string script = Path.Combine(folder, "Desktop", "Start-Preview.ps1");
            if (!File.Exists(script) && location.Name.Equals("Desktop", StringComparison.OrdinalIgnoreCase)
                && location.Parent != null && File.Exists(Path.Combine(folder, "Start-Preview.ps1"))) {
                script = Path.Combine(folder, "Start-Preview.ps1");
                folder = location.Parent.FullName;
            }

            WriteStartup("DEBUG", "Checking the startup script before launching Windows PowerShell.");
            WriteStartup("CONTEXT", smoke ? "Starting local desktop checks." : "Starting the portable desktop.");
            if (args.Length != 0 && !smoke) {
                outcome = "refused";
                WriteStartup("ERROR", "Unsupported launch arguments. No process started. Double-click Start ECC Preview.exe without arguments and check for the dashboard.");
                return 2;
            }
            File.GetAttributes(script);
            stage = "spawn";
            string shell = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");
            var start = new ProcessStartInfo(shell, "-NoProfile -STA -ExecutionPolicy Bypass -File \""+script+"\"" + (smoke ? " -Smoke" : "")) {
                WorkingDirectory = folder, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardError = true
            };
            start.EnvironmentVariables["ECC_BOOTSTRAP_REQUEST"]=request;
            using(var process = Process.Start(start)) {
                stage = "worker-exit";
                outcome = "unknown-delivery";
                WriteStartup("PERF", "Created the startup worker after "+clock.ElapsedMilliseconds+" ms.");
                // A dismissed splash can exit nonzero without a second error.
                // Preserve that boundary without retaining or displaying stderr.
                Stream errorPipe = process.StandardError.BaseStream;
                bool hasWorkerError = errorPipe.ReadByte() >= 0;
                if (hasWorkerError) errorPipe.CopyTo(Stream.Null);
                process.WaitForExit();
                outcome = process.ExitCode == 0 ? "completed" : "failed";
                string status = "Startup worker exited with code "+process.ExitCode+".";
                if (process.ExitCode != 0) {
                    status += " Check that game folders are separate from ECC storage. If a startup log was created, review Logs\\Startup\\Preview.log.";
                    WriteStartup("ERROR",status);
                    if (!smoke && hasWorkerError && String.IsNullOrEmpty(Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN")))
                        MessageBox.Show(status, "Starting ECC", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                return process.ExitCode;
            }
        } catch(Exception ex) {
            string reason = stage=="package" ?
                (ex is UnauthorizedAccessException ? "Access denied to Desktop\\Start-Preview.ps1. Check Read permission in Properties." :
                ex is FileNotFoundException || ex is DirectoryNotFoundException ? "Desktop\\Start-Preview.ps1 is missing. Extract the complete ECC ZIP." :
                "Check that the extracted ECC folder is on a readable local drive.") :
                stage=="spawn" ? "Windows PowerShell did not start. Check Windows PowerShell access." :
                "Windows PowerShell started but its exit is unconfirmed. Check Task Manager before reopening ECC.";
            WriteStartup("ERROR",reason);
            if (!smoke && String.IsNullOrEmpty(Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN")))
                MessageBox.Show(reason, "Starting ECC", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        } finally {
            WriteStartup("CONTEXT","Portable startup result="+outcome+". Check Preview.log for desktop readiness.");
            WriteStartup("PERF","totalMs="+clock.ElapsedMilliseconds+" queueMs=0 retries=0 skipped=0 drops=0 including desktop session.");
        }
    }
}
