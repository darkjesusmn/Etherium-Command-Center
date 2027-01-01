using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

namespace Ecc {
    public enum PzPlayerQueryStage { Armed, Waiting, Observed, Failed, Cancelled }
    public sealed class PzPlayerQuerySnapshot {
        public Guid QueryToken { get; internal set; }
        public PzPlayerQueryStage Stage { get; internal set; }
        public int Count { get; internal set; }
        public int ProcessId { get; internal set; }
        public long ProcessStartedUtcTicks { get; internal set; }
        public long FencePosition { get; internal set; }
        public long BytesRead { get; internal set; }
        public int RejectedHeaders { get; internal set; }
        public string Reason { get; internal set; }
        public string FailureKind { get; internal set; }
        public long LastCheckedElapsedMilliseconds { get; internal set; }
        public long Polls { get; internal set; }
        public long ReadVisits { get; internal set; }
        public long ReadCompleted { get; internal set; }
        public long LinesRead { get; internal set; }
        public long LinesExamined { get; internal set; }
        public long CandidateHeaders { get; internal set; }
        public long MalformedHeaders { get; internal set; }
        public long InvalidTimeHeaders { get; internal set; }
        public long AmbiguousTimeHeaders { get; internal set; }
        public long StaleHeaders { get; internal set; }
        public long FutureHeaders { get; internal set; }
        public long VisitFailures { get; internal set; }
        public long RecoveredEncodingBytes { get; internal set; }
        public long? RemainingBytes { get; internal set; }
        public int? BufferedCharacters { get; internal set; }
        public string Detail { get; internal set; }
    }

    // Background adapter primitive. This reads independently of the monitor/parser and
    // never writes to their caches or queues. It observes fresh server state; PZ does not
    // echo the ECC query token, so this is not wire-level command/response correlation.
    public sealed class PzPlayerQuery {
        [StructLayout(LayoutKind.Sequential)] private struct Stamp { public uint Low, High; }
        [StructLayout(LayoutKind.Sequential)] private struct FileInformation {
            public uint Attributes; public Stamp Creation, Access, Write;
            public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
        }
        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out FileInformation info);
        private static readonly Regex Header = new Regex(
            @"^\[(?<stamp>[^\]\r\n]+)\]\s+LOG\s*:\s*General\s+(?:f:\d+\s*)?(?:st:[\d,]+\s*)?>\s*Players connected\s*\((?<count>[0-9]+)\):\s*\.?\s*$",
            RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));
        private static readonly string[] Formats = { "dd-MM-yy HH:mm:ss.fff", "yyyy-MM-dd HH:mm:ss.fff" };
        private readonly object gate = new object();
        private readonly BoundedLogReader reader;
        private readonly string path, fileIdentity;
        private readonly byte[] anchor;
        private readonly Func<long> clock;
        private readonly Func<DateTime> utcClock;
        private readonly TimeZoneInfo logTimeZone;
        private readonly Guid queryToken;
        private readonly int processId;
        private readonly long startedTicks, expires, armedClock;
        private readonly DateTime notBeforeUtc;
        private readonly long fence;
        private long lastClock, bytes;
        private int count = -1, rejected;
        private long polls, readAttempts, readCompleted, linesRead, linesExamined, candidates;
        private long malformed, invalidTime, ambiguousTime, stale, future, readFailures, recovered;
        private long? remaining;
        private int? buffered;
        private string reason = "armed", failureKind = "none";
        private PzPlayerQueryStage stage = PzPlayerQueryStage.Armed;
        private string detail = "Live log anchored; player command has not reported a successful send.";

        public PzPlayerQuery(string path, Guid token, int pid, long processStartedUtcTicks)
            : this(path, token, pid, processStartedUtcTicks, NewClock(), delegate { return DateTime.UtcNow; }) { }
        private static Func<long> NewClock() { Stopwatch watch = Stopwatch.StartNew(); return delegate { return watch.ElapsedMilliseconds; }; }
        public PzPlayerQuery(string path, Guid token, int pid, long processStartedUtcTicks, Func<long> milliseconds, Func<DateTime> utcNow)
            : this(path, token, pid, processStartedUtcTicks, milliseconds, utcNow, TimeZoneInfo.Local) { }
        // An explicit zone permits deterministic DST validation without changing the PC's clock/zone.
        public PzPlayerQuery(string path, Guid token, int pid, long processStartedUtcTicks, Func<long> milliseconds, Func<DateTime> utcNow, TimeZoneInfo timeZone) {
            if (token == Guid.Empty || pid <= 0 || processStartedUtcTicks <= 0) throw new ArgumentException("Verified process identity and query token required.");
            if (milliseconds == null || utcNow == null || timeZone == null) throw new ArgumentNullException("clockOrZone");
            logTimeZone = timeZone;
            clock = milliseconds; utcClock = utcNow; queryToken = token; processId = pid; startedTicks = processStartedUtcTicks;
            lastClock = clock();
            if (lastClock < 0 || lastClock > long.MaxValue - 15000) throw new ArgumentOutOfRangeException("milliseconds");
            expires = lastClock + 15000;
            armedClock = lastClock;
            DateTime now = Utc();
            // PZ's observed log stamp has millisecond precision.
            notBeforeUtc = new DateTime(now.Ticks - now.Ticks % TimeSpan.TicksPerMillisecond, DateTimeKind.Utc);
            reader = new BoundedLogReader(path, true, 65536);
            string[] prior = reader.Read(65536, 128);
            if (reader.ResetReason != "Anchored" || prior.Length != 0 || reader.BacklogBytes != 0)
                throw new InvalidOperationException("Could not establish an empty live-log boundary before query send.");
            fence = reader.Position;
            remaining = reader.BacklogBytes;
            buffered = reader.BufferedChars;
            this.path = path;
            using (FileStream stream = Open()) {
                fileIdentity = Identity(stream);
                anchor = ReadAnchor(stream);
            }
        }
        private FileStream Open() { return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete); }
        private static string Identity(FileStream stream) {
            FileInformation info;
            if (!GetFileInformationByHandle(stream.SafeFileHandle, out info))
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "Player-query file identity unavailable.");
            return info.Volume + "|" + info.IndexHigh + "|" + info.IndexLow + "|" + info.Creation.High + "|" + info.Creation.Low;
        }
        private byte[] ReadAnchor(FileStream stream) {
            if (stream.Length < fence) throw new InvalidDataException("Player-query log shrank before its boundary.");
            int size = (int)Math.Min(64, fence); byte[] data = new byte[size]; stream.Position = fence - size;
            int read = 0;
            while (read < size) { int n = stream.Read(data, read, size - read); if (n == 0) throw new EndOfStreamException("Player-query anchor incomplete."); read += n; }
            return data;
        }
        private void VerifyAnchor() {
            using (FileStream stream = Open()) {
                if (Identity(stream) != fileIdentity) throw new InvalidDataException("Player-query log file was replaced.");
                byte[] current = ReadAnchor(stream);
                for (int i = 0; i < current.Length; i++) if (current[i] != anchor[i])
                    throw new InvalidDataException("Player-query log boundary was rewritten.");
            }
        }
        private DateTime Utc() {
            DateTime now = utcClock();
            if (now.Kind != DateTimeKind.Utc) throw new InvalidOperationException("Query clock must supply UTC.");
            return now;
        }
        private bool Active() { return stage == PzPlayerQueryStage.Armed || stage == PzPlayerQueryStage.Waiting; }
        private void Fail(string code, string message) { stage = PzPlayerQueryStage.Failed; count = -1; reason = code; detail = message; }
        private bool Check(Guid token, int pid, long created) {
            if (token != queryToken) throw new InvalidOperationException("Stale player-query owner.");
            if (stage == PzPlayerQueryStage.Failed || stage == PzPlayerQueryStage.Cancelled) return false;
            if (pid != processId || created != startedTicks) { Fail("process_changed", "Server instance changed or exited; player observation refused."); return false; }
            long now = clock();
            if (now < lastClock || now < 0) { Fail("clock_backwards", "Query clock moved backwards; player observation refused."); return false; }
            lastClock = now;
            if (now >= expires) { Fail("timeout", "Fresh player query timed out; player count remains unknown."); return false; }
            return Active();
        }
        public bool ReportSend(Guid token, int pid, long created, bool sent) {
            lock (gate) {
                if (!Check(token, pid, created) || stage != PzPlayerQueryStage.Armed) return false;
                if (!sent) { Fail("send_failed", "Player command transport failed; player count remains unknown."); return false; }
                stage = PzPlayerQueryStage.Waiting; reason = "waiting"; detail = "Waiting for a newly appended, timestamped player-count header."; return true;
            }
        }
        // Also compiled alone by Add-Type. The desktop worker owns the optional numeric collector.
        private static void RecordWorkerSpan(string name, long since, bool failed) {
            try {
                var work=AppDomain.CurrentDomain.GetData("Ecc.WorkerTiming") as System.Collections.Hashtable;
                if(work==null)return;
                double ms=(System.Diagnostics.Stopwatch.GetTimestamp()-since)*1000.0/System.Diagnostics.Stopwatch.Frequency;
                lock(work.SyncRoot) {
                    var row=work[name] as System.Collections.Hashtable;
                    if(row==null)work[name]=row=new System.Collections.Hashtable();
                    row["calls"]=Convert.ToInt32(row["calls"])+1;
                    row["errors"]=Convert.ToInt32(row["errors"])+(failed?1:0);
                    row["ms"]=Convert.ToDouble(row["ms"])+ms;
                }
            } catch(Exception) { /* Timing must never affect the caller. */ }
        }
        public PzPlayerQuerySnapshot Poll(Guid token, int pid, long created) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=PollMeasured(token, pid, created);
                failed=value.Stage==PzPlayerQueryStage.Failed;
                return value;
            } finally { RecordWorkerSpan("PzPlayerQuery.Poll",since,failed); }
        }
        private PzPlayerQuerySnapshot PollMeasured(Guid token, int pid, long created) {
            lock (gate) {
                if (!Check(token, pid, created) || stage != PzPlayerQueryStage.Waiting) return Copy();
                polls++;
                try {
                    DateTime now = Utc();
                    if (now < notBeforeUtc) { Fail("wall_clock_before", "Wall clock moved before the query boundary; player count remains unknown."); return Copy(); }
                    if ((now - notBeforeUtc).TotalMilliseconds > 15001) { Fail("wall_clock_after", "Wall clock moved beyond the query window; player count remains unknown."); return Copy(); }
                    // RemainingBytes describes the latest successful read, never a failed visit.
                    remaining = null; buffered = null;
                    readAttempts++;
                    VerifyAnchor();
                    string[] lines = reader.Read(65536, 128); bytes += reader.LastReadBytes;
                    readCompleted++; linesRead += lines.Length; recovered += reader.LastReadRecoveredEncodingBytes;
                    remaining = reader.BacklogBytes;
                    buffered = reader.BufferedChars;
                    if (reader.ResetReason.Length != 0) { remaining = null; buffered = null; Fail("file_changed", "Live log was replaced or truncated; query must be retried against a new boundary."); return Copy(); }
                    if (bytes > 1048576) { Fail("byte_budget", "Player query exceeded its bounded log-read budget; player count remains unknown."); return Copy(); }
                    VerifyAnchor();
                    long previousCandidates = candidates;
                    bool conflictingRow = false;
                    int accepted = -1;
                    foreach (string line in lines) {
                        linesExamined++;
                        if (line.TrimStart().StartsWith("-", StringComparison.Ordinal) ||
                            line.IndexOf("> -", StringComparison.Ordinal) >= 0 ||
                            line.IndexOf("fully connected", StringComparison.OrdinalIgnoreCase) >= 0) conflictingRow = true;
                        if (line.IndexOf("Players connected", StringComparison.Ordinal) < 0) continue;
                        candidates++;
                        Match match = Header.Match(line);
                        DateTime localStamp;
                        int observed;
                        if (!match.Success || !DateTime.TryParseExact(match.Groups["stamp"].Value, Formats, CultureInfo.InvariantCulture,
                            DateTimeStyles.None, out localStamp) ||
                            !Int32.TryParse(match.Groups["count"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out observed)) { rejected++; malformed++; continue; }
                        if (logTimeZone.IsInvalidTime(localStamp)) { rejected++; invalidTime++; continue; }
                        if (logTimeZone.IsAmbiguousTime(localStamp)) { rejected++; ambiguousTime++; continue; }
                        DateTime stamp = TimeZoneInfo.ConvertTimeToUtc(localStamp, logTimeZone);
                        if (stamp < notBeforeUtc) { rejected++; stale++; continue; }
                        if (stamp > now) { rejected++; future++; continue; }
                        // The complete count header is authoritative for occupancy; an
                        // incomplete/empty names array must not turn a positive count into 0.
                        // An unread tail can contain a conflicting positive count.
                        // Require a new zero at the end of a drained visit.
                        if (observed == 0 && (remaining > 0 || buffered > 0)) continue;
                        accepted = observed;
                        // A second header can arrive in the same bounded visit.
                        // Never clear an occupied server on an earlier zero.
                        if (observed > 0) break;
                    }
                    // A zero paired with names or another possible reply is
                    // ambiguous. Only a positive count can override it.
                    if (accepted == 0 && (conflictingRow || candidates - previousCandidates != 1 || reader.LastReadRecoveredEncodingBytes != 0))
                        accepted = -1;
                    if (accepted >= 0 && Check(token, pid, created)) {
                        count = accepted; stage = PzPlayerQueryStage.Observed; reason = "observed";
                        detail = "Newly appended timestamped count header observed for the query's server instance.";
                    }
                } catch (Exception error) {
                    if (!(error is System.IO.IOException) && !(error is InvalidDataException) && !(error is UnauthorizedAccessException) &&
                        !(error is System.Text.DecoderFallbackException) && !(error is System.ComponentModel.Win32Exception) &&
                        !(error is RegexMatchTimeoutException)) throw;
                    readFailures++; remaining = null; buffered = null;
                    failureKind = error is InvalidDataException ? "invalid_data" : error is UnauthorizedAccessException ? "access" :
                        error is System.Text.DecoderFallbackException ? "encoding" : error is System.ComponentModel.Win32Exception ? "identity" :
                        error is RegexMatchTimeoutException ? "regex_timeout" : "io";
                    Fail("read_failed", "Player-query log read failed: " + error.GetType().Name + "; player count remains unknown.");
                }
                return Copy();
            }
        }
        public bool Cancel(Guid token) {
            lock (gate) {
                if (token != queryToken) throw new InvalidOperationException("Stale player-query owner.");
                if (!Active()) return false;
                stage = PzPlayerQueryStage.Cancelled; reason = "cancelled"; detail = "Player query cancelled; player count remains unknown."; count = -1; return true;
            }
        }
        private PzPlayerQuerySnapshot Copy() {
            return new PzPlayerQuerySnapshot { QueryToken = queryToken, Stage = stage, Count = count, ProcessId = processId, ProcessStartedUtcTicks = startedTicks,
                FencePosition = fence, BytesRead = bytes, RejectedHeaders = rejected, Detail = detail,
                Reason = reason, FailureKind = failureKind, LastCheckedElapsedMilliseconds = lastClock - armedClock,
                Polls = polls, ReadVisits = readAttempts, ReadCompleted = readCompleted, LinesRead = linesRead, LinesExamined = linesExamined,
                CandidateHeaders = candidates, MalformedHeaders = malformed, InvalidTimeHeaders = invalidTime, AmbiguousTimeHeaders = ambiguousTime,
                StaleHeaders = stale, FutureHeaders = future, VisitFailures = readFailures, RecoveredEncodingBytes = recovered, RemainingBytes = remaining, BufferedCharacters = buffered };
        }
        public PzPlayerQuerySnapshot Snapshot { get { lock (gate) { return Copy(); } } }
    }
}
