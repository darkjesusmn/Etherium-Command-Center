using System;
using System.IO;
using System.Diagnostics;
using System.Windows.Forms;

internal static class PreviewLauncher {
    private static string log;
    private static readonly string request = Guid.NewGuid().ToString("N");
    private static string stage = "package";
    private static string outcome = "failed";
    private static void WriteStartup(string level, string text) {
        if (log == null) return;
        try {
            // This bootstrap runs before PowerShell has loaded ECC's local path guard.
            string drive = Path.GetPathRoot(log);
            if (drive.Length != 3 || new DriveInfo(drive).DriveType != DriveType.Fixed) return;
            string part = drive;
            foreach (string name in log.Substring(3).Split('\\')) {
                part = Path.Combine(part, name);
                if ((Directory.Exists(part) || File.Exists(part)) &&
                    (File.GetAttributes(part) & FileAttributes.ReparsePoint) != 0) return;
            }
            Directory.CreateDirectory(Path.GetDirectoryName(log));
            Guid parent;
            string origin = Guid.TryParseExact(Environment.GetEnvironmentVariable("ECC_UPDATE_REQUEST"),"N",out parent)
                ? parent.ToString("N") : "none";
            File.AppendAllText(log, DateTime.Now.ToString("s")+"  ["+level+"] PreviewLauncher.cs | request="+request+
                " parent="+origin+" stage="+stage+" attempt=1 target=Start-Preview.ps1 "+text+Environment.NewLine);
        } catch (Exception) { Console.Error.WriteLine("ECC bootstrap log unavailable."); }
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
            log = Path.Combine(folder, "Logs", "Startup", "Preview.log");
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
                    status += " Open Logs\\Startup\\Preview.log and check the last startup attempt before reopening ECC.";
                    WriteStartup("ERROR",status);
                    if (smoke) Console.Error.WriteLine(status);
                    else if (hasWorkerError && String.IsNullOrEmpty(Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN")))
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
            if (smoke) Console.Error.WriteLine(reason);
            else if (String.IsNullOrEmpty(Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN")))
                MessageBox.Show(reason, "Starting ECC", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        } finally {
            WriteStartup("CONTEXT","Portable startup result="+outcome+". Check Preview.log for desktop readiness.");
            WriteStartup("PERF","totalMs="+clock.ElapsedMilliseconds+" queueMs=0 retries=0 skipped=0 drops=0 including desktop session.");
        }
    }
}
