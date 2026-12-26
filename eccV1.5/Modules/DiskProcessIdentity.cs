using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    public sealed class DiskProcessObservation {
        public readonly bool Valid;
        public readonly long StartedUtc, ObservedQpc;
        public readonly uint Error;
        public DiskProcessObservation(bool valid, long startedUtc, long observedQpc, uint error) {
            if (observedQpc < 0 || (valid && (startedUtc <= 0 || error != 0))) throw new ArgumentException("Invalid process observation.");
            Valid = valid; StartedUtc = startedUtc; ObservedQpc = observedQpc; Error = error;
        }
    }
    public interface IDiskProcessProbe { DiskProcessObservation Read(int pid); }
    // Only transient QUERY_LIMITED_INFORMATION|SYNCHRONIZE access. Process object
    // creation time is authoritative; no cached Process object or CIM PID-only guess.
    // This does not read/verify the ETW kernel object pointer or certify delivery.
    public sealed class WindowsDiskProcessProbe : IDiskProcessProbe {
        [StructLayout(LayoutKind.Sequential)] private struct FileTime { public uint Low, High; }
        [DllImport("kernel32.dll", SetLastError = true)] private static extern SafeProcessHandle OpenProcess(uint access, bool inherit, int pid);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern uint GetProcessId(SafeProcessHandle process);
        [DllImport("kernel32.dll", SetLastError = true)] [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetProcessTimes(SafeProcessHandle process, out FileTime creation, out FileTime exit, out FileTime kernel, out FileTime user);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern uint WaitForSingleObject(SafeProcessHandle process, uint milliseconds);
        private static DiskProcessObservation Unavailable(uint error) { return new DiskProcessObservation(false, 0, Stopwatch.GetTimestamp(), error); }
        public DiskProcessObservation Read(int pid) {
            var report = DiskTiming.Report;
            if (report == null) return ReadCore(pid);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = ReadCore(pid);
                failed = !value.Valid;
                return value;
            } finally { report("Sampler.DiskProcessIdentity", started, failed); }
        }
        private DiskProcessObservation ReadCore(int pid) {
            if (pid <= 0) throw new ArgumentException("Invalid process PID.");
            if (Environment.OSVersion.Platform != PlatformID.Win32NT) return Unavailable(50);
            using (SafeProcessHandle process = OpenProcess(0x1000U | 0x100000U, false, pid)) {
                if (process == null || process.IsInvalid) return Unavailable((uint)Marshal.GetLastWin32Error());
                uint observedPid = GetProcessId(process);
                if (observedPid == 0) return Unavailable((uint)Marshal.GetLastWin32Error());
                if (observedPid != (uint)pid) return Unavailable(87);
                FileTime creation, exit, kernel, user;
                if (!GetProcessTimes(process, out creation, out exit, out kernel, out user)) return Unavailable((uint)Marshal.GetLastWin32Error());
                // WAIT_TIMEOUT proves that this retained object is still alive.
                // ExitCode==STILL_ACTIVE is insufficient: 259 can be an exit code.
                uint wait = WaitForSingleObject(process, 0);
                if (wait != 258) return Unavailable(wait == UInt32.MaxValue ? (uint)Marshal.GetLastWin32Error() : 1168U);
                long fileTime = (long)(((ulong)creation.High << 32) | creation.Low);
                long birth;
                try { birth = DateTime.FromFileTimeUtc(fileTime).Ticks; }
                catch (ArgumentOutOfRangeException) { return Unavailable(13); }
                birth -= birth % 10; // Same CIM microsecond normalization as profile ownership.
                return new DiskProcessObservation(true, birth, Stopwatch.GetTimestamp(), 0);
            }
        }
    }
}
