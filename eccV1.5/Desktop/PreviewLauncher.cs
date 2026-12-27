using System;
using System.IO;
using System.Diagnostics;
using System.Windows.Forms;

internal static class PreviewLauncher {
    private static string log;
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
            File.AppendAllText(log, DateTime.Now.ToString("s")+"  ["+level+"] PreviewLauncher.cs | "+text+Environment.NewLine);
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
            WriteStartup("CONTEXT", smoke ? "Starting local desktop checks." : "Starting the portable desktop.");
            if (args.Length != 0 && !smoke) {
                WriteStartup("ERROR", "Unsupported launch arguments. Start ECC without arguments.");
                return 2;
            }
            WriteStartup("DEBUG", "Checking the startup script before launching Windows PowerShell.");
            if (!File.Exists(script)) throw new FileNotFoundException("Extract the entire ECC preview ZIP before starting.");
            string shell = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");
            var start = new ProcessStartInfo(shell, "-NoProfile -STA -ExecutionPolicy Bypass -File \""+script+"\"" + (smoke ? " -Smoke" : "")) {
                WorkingDirectory = folder, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardError = true
            };
            using(var process = Process.Start(start)) {
                WriteStartup("PERF", "Created the startup worker after "+clock.ElapsedMilliseconds+" ms.");
                string error = process.StandardError.ReadToEnd();
                process.WaitForExit();
                WriteStartup(process.ExitCode == 0 ? "CONTEXT" : "ERROR", "Startup worker exited with code "+process.ExitCode+".");
                if (smoke) Console.Error.Write(error);
                else if (process.ExitCode != 0 && !String.IsNullOrWhiteSpace(error))
                    MessageBox.Show(error, "Starting ECC", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return process.ExitCode;
            }
        } catch(Exception ex) {
            WriteStartup("ERROR", "Launch failed ("+ex.GetType().Name+"). Check package and folder access.");
            if (smoke) Console.Error.WriteLine(ex.Message);
            else MessageBox.Show(ex.Message, "Starting ECC", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        } finally { WriteStartup("PERF", "Launcher lifetime including the desktop session was "+clock.ElapsedMilliseconds+" ms."); }
    }
}
