using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace Ecc {
    // Decision/ownership only. No timer, thread, IO, process control or callback lives here.
    // The adapter must verify the real process identity before every external send/dispatch.
    public enum PzAction { Stop, Restart }
    public enum PzActionSource { Ecc, Discord, Scheduled, EccExit, Idle }
    public enum PzCountdownStage { QueryingPlayers, InitialWarning, Countdown, Ready, Dispatching, Completed, Cancelled, Failed, Invalidated }

    public sealed class PzCountdownSnapshot {
        public Guid Token { get; internal set; }
        public string Prefix { get; internal set; }
        public int ProcessId { get; internal set; }
        public long ProcessStartedUtcTicks { get; internal set; }
        public PzAction Action { get; internal set; }
        public PzActionSource Source { get; internal set; }
        public PzCountdownStage Stage { get; internal set; }
        public long DeadlineMilliseconds { get; internal set; }
        public long RemainingMilliseconds { get; internal set; }
        public string Detail { get; internal set; }
        public int PlayerCount { get; internal set; }
        public Guid QueryToken { get; internal set; }
    }

    public sealed class PzCountdownAdmission {
        public bool Accepted { get; internal set; }
        public bool Duplicate { get; internal set; }
        public string Reason { get; internal set; }
        public PzCountdownSnapshot Snapshot { get; internal set; }
    }

    public sealed class PzWarningClaim {
        public Guid DeliveryToken { get; internal set; }
        public int Seconds { get; internal set; }
        public int SkippedWarnings { get; internal set; }
    }

    public sealed class PzLifecycleCountdown {
        private sealed class Entry {
            internal Guid Token = Guid.NewGuid(), QueryToken = Guid.NewGuid(), DeliveryToken;
            internal string Prefix, Detail = "Waiting for a fresh, complete player query response.";
            internal int ProcessId, PlayerCount = -1, NextWarning, DeliverySeconds;
            internal long ProcessStartedUtcTicks, QueryDeadline, Deadline;
            internal long NextCheck, CheckExpires;
            internal Guid CheckToken;
            internal bool Confirming;
            internal PzAction Action;
            internal PzActionSource Source;
            internal PzCountdownStage Stage = PzCountdownStage.QueryingPlayers;
        }
        private static readonly int[] Warnings = { 240, 180, 120, 60, 30, 20, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1 };
        private readonly object gate = new object();
        private readonly Dictionary<string, Entry> entries = new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);
        private readonly Func<long> clock;
        private long lastClock = -1;
        private bool closing;

        public PzLifecycleCountdown() {
            Stopwatch watch = Stopwatch.StartNew();
            clock = delegate { return watch.ElapsedMilliseconds; };
        }
        // Test seam: milliseconds on a monotonic clock, not wall-clock timestamps.
        public PzLifecycleCountdown(Func<long> monotonicMilliseconds) {
            if (monotonicMilliseconds == null) throw new ArgumentNullException("monotonicMilliseconds");
            clock = monotonicMilliseconds;
        }
        private long Now() {
            long value = clock();
            if (value < 0 || value < lastClock || value > long.MaxValue - 300000)
                throw new InvalidOperationException("Countdown clock must be monotonic and in range.");
            lastClock = value;
            return value;
        }
        private static bool Terminal(Entry e) {
            return e.Stage == PzCountdownStage.Completed || e.Stage == PzCountdownStage.Cancelled ||
                e.Stage == PzCountdownStage.Failed || e.Stage == PzCountdownStage.Invalidated;
        }
        private Entry Owned(string prefix, Guid token) {
            Entry e;
            if (prefix == null || !entries.TryGetValue(prefix, out e) || token == Guid.Empty || e.Token != token)
                throw new InvalidOperationException("Countdown owner is stale or unavailable.");
            return e;
        }
        private bool Verify(Entry e, int pid, long started) {
            if (Terminal(e)) return false;
            if (e.ProcessId == pid && e.ProcessStartedUtcTicks == started) return true;
            // An irreversible handoff retains ownership until its adapter finishes.
            if (e.Stage == PzCountdownStage.Dispatching) return false;
            e.Stage = PzCountdownStage.Invalidated;
            e.Detail = "Server instance changed or exited; delayed action invalidated.";
            return false;
        }
        private static void ExpireQuery(Entry e, long now) {
            if (e.Stage == PzCountdownStage.QueryingPlayers && now >= e.QueryDeadline) {
                e.Stage = PzCountdownStage.Failed;
                e.Detail = "Fresh player query timed out; no shutdown authorized.";
            }
        }
        private PzCountdownSnapshot Copy(Entry e, long now) {
            return new PzCountdownSnapshot { Token = e.Token, Prefix = e.Prefix, ProcessId = e.ProcessId,
                ProcessStartedUtcTicks = e.ProcessStartedUtcTicks, Action = e.Action, Source = e.Source,
                Stage = e.Stage, DeadlineMilliseconds = e.Deadline,
                RemainingMilliseconds = e.Deadline > 0 ? Math.Max(0, e.Deadline - now) : 0,
                PlayerCount = e.PlayerCount, QueryToken = e.QueryToken, Detail = e.Detail };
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
        public PzCountdownAdmission Admit(string prefix, PzAction action, PzActionSource source, int pid, long startedUtcTicks) {
            long since=System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed=true;
            try {
                var value=AdmitMeasured(prefix, action, source, pid, startedUtcTicks);
                failed=false;
                return value;
            } finally { RecordWorkerSpan("PzLifecycleCountdown.Admit",since,failed); }
        }
        private PzCountdownAdmission AdmitMeasured(string prefix, PzAction action, PzActionSource source, int pid, long startedUtcTicks) {
            if (String.IsNullOrWhiteSpace(prefix)) throw new ArgumentException("Profile prefix is required.", "prefix");
            if (pid <= 0 || startedUtcTicks <= 0) throw new ArgumentException("Verified PID and process creation time are required.");
            if (!Enum.IsDefined(typeof(PzAction), action) || !Enum.IsDefined(typeof(PzActionSource), source))
                throw new ArgumentException("Unknown action or source.");
            lock (gate) {
                long now = Now();
                if (closing) return new PzCountdownAdmission { Reason = "Countdown admission is closed for ECC shutdown." };
                Entry e;
                if (entries.TryGetValue(prefix, out e)) {
                    // A new instance must not inherit or silently supersede an older owned action.
                    bool duplicate = !Terminal(e) && e.Action == action && e.ProcessId == pid && e.ProcessStartedUtcTicks == startedUtcTicks;
                    return new PzCountdownAdmission { Duplicate = duplicate, Snapshot = Copy(e, now),
                        Reason = duplicate ? "Action already owned; original deadline retained." : "An existing action still owns this profile; explicit release is required." };
                }
                e = new Entry { Prefix = prefix.ToUpperInvariant(), Action = action, Source = source,
                    ProcessId = pid, ProcessStartedUtcTicks = startedUtcTicks, QueryDeadline = now + 15000 };
                entries[prefix] = e;
                return new PzCountdownAdmission { Accepted = true, Snapshot = Copy(e, now), Reason = "Fresh player query required." };
            }
        }

        // Only a complete query response correlated by the adapter to this token and exact
        // process may authorize immediate shutdown. A cached or truncated list is insufficient.
        public bool ObservePlayers(string prefix, Guid token, Guid queryToken, int pid, long startedUtcTicks, int count, bool complete) {
            if (count < 0) throw new ArgumentOutOfRangeException("count");
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (!Verify(e, pid, startedUtcTicks)) return false;
                ExpireQuery(e, now);
                if (e.Stage != PzCountdownStage.QueryingPlayers || e.QueryToken != queryToken || !complete) return false;
                e.PlayerCount = count;
                e.Stage = count == 0 ? PzCountdownStage.Ready : PzCountdownStage.InitialWarning;
                e.Detail = count == 0 ? "Fresh query confirmed zero players; ready for safe lifecycle action." : "Players online; initial five-minute warning required.";
                return true;
            }
        }

        public PzWarningClaim ClaimWarning(string prefix, Guid token, int pid, long startedUtcTicks) {
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (!Verify(e, pid, startedUtcTicks)) return null;
                ExpireQuery(e, now);
                if (e.DeliveryToken != Guid.Empty) return null;
                int seconds, skipped = 0;
                if (e.Stage == PzCountdownStage.InitialWarning) seconds = 300;
                else if (e.Stage == PzCountdownStage.Countdown) {
                    long remaining = e.Deadline - now;
                    if (remaining <= 0) { e.Stage = PzCountdownStage.Ready; e.Detail = "Warning deadline reached; ready for safe lifecycle action."; return null; }
                    if (e.NextWarning >= Warnings.Length || remaining > Warnings[e.NextWarning] * 1000L) return null;
                    int next = e.NextWarning;
                    while (next + 1 < Warnings.Length && remaining <= Warnings[next + 1] * 1000L) next++;
                    skipped = next - e.NextWarning;
                    e.NextWarning = next + 1;
                    // Never announce a threshold from the past as if it were current.
                    seconds = (int)((remaining + 999) / 1000);
                } else return null;
                e.DeliveryToken = Guid.NewGuid(); e.DeliverySeconds = seconds;
                return new PzWarningClaim { DeliveryToken = e.DeliveryToken, Seconds = seconds, SkippedWarnings = skipped };
            }
        }

        public bool CompleteWarning(string prefix, Guid token, Guid deliveryToken, int pid, long startedUtcTicks, bool sent) {
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (deliveryToken == Guid.Empty || e.DeliveryToken != deliveryToken) return false;
                if (Terminal(e)) { e.DeliveryToken = Guid.Empty; return false; }
                if (!Verify(e, pid, startedUtcTicks)) { e.DeliveryToken = Guid.Empty; return false; }
                e.DeliveryToken = Guid.Empty;
                if (!sent) {
                    e.Stage = PzCountdownStage.Failed;
                    e.Detail = "Player warning transport failed; no shutdown authorized.";
                    return true;
                }
                if (e.Stage == PzCountdownStage.InitialWarning) {
                    // Players receive a full five minutes after the first warning is sent.
                    e.Deadline = now + 300000; e.NextCheck = now + 30000;
                    e.Stage = PzCountdownStage.Countdown;
                }
                e.Detail = "Player warning sent: " + e.DeliverySeconds + " seconds.";
                return true;
            }
        }

        // The first delivered warning anchors every check. A slow visit skips
        // missed slots instead of bursting requests or moving the deadline.
        public Guid ClaimRecheck(string prefix, Guid token, int pid, long startedUtcTicks) {
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (!Verify(e,pid,startedUtcTicks) || e.Stage != PzCountdownStage.Countdown ||
                    e.DeliveryToken != Guid.Empty || e.CheckToken != Guid.Empty || now >= e.Deadline) return Guid.Empty;
                if (now >= e.CheckExpires) e.Confirming = false;
                if (!e.Confirming) {
                    if (now < e.NextCheck) return Guid.Empty;
                    do { e.NextCheck += 30000; } while (e.NextCheck <= now);
                }
                e.CheckExpires = Math.Min(e.Deadline, now + 15000);
                return e.CheckToken = Guid.NewGuid();
            }
        }

        // A first zero only requests another independently fenced query. A
        // positive or unknown reply cancels that opportunity, never the timer.
        public string FinishRecheck(string prefix, Guid token, Guid check, int pid, long startedUtcTicks, int count) {
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (check == Guid.Empty || e.CheckToken != check) return "stale";
                e.CheckToken = Guid.Empty;
                bool confirming = e.Confirming;
                e.Confirming = false;
                if (!Verify(e,pid,startedUtcTicks)) return "stale";
                // ClaimWarning may have advanced the deadline while this query was pending.
                if (e.Stage == PzCountdownStage.Ready && now >= e.Deadline) return "unknown";
                if (e.Stage != PzCountdownStage.Countdown) return "stale";
                if (count < 0 || now >= e.CheckExpires) return "unknown";
                if (count > 0) { e.PlayerCount = count; return "occupied"; }
                if (!confirming) {
                    e.Confirming = true;
                    e.CheckExpires = Math.Min(e.Deadline, now + 15000);
                    return "confirm";
                }
                e.PlayerCount = 0;
                e.Stage = PzCountdownStage.Ready;
                e.Detail = "Two fresh counts confirmed empty before the warning deadline.";
                return "empty";
            }
        }

        public bool TryBeginDispatch(string prefix, Guid token, int pid, long startedUtcTicks) {
            lock (gate) {
                long now = Now(); Entry e = Owned(prefix, token);
                if (!Verify(e, pid, startedUtcTicks)) return false;
                ExpireQuery(e, now);
                if (e.DeliveryToken != Guid.Empty || e.CheckToken != Guid.Empty) return false;
                if (e.Stage == PzCountdownStage.Countdown && now >= e.Deadline) e.Stage = PzCountdownStage.Ready;
                if (e.Stage != PzCountdownStage.Ready) return false;
                e.Stage = PzCountdownStage.Dispatching; e.Detail = "Safe lifecycle action claimed; completion still pending.";
                return true;
            }
        }
        public void CompleteDispatch(string prefix, Guid token, bool succeeded) {
            lock (gate) {
                Now(); Entry e = Owned(prefix, token);
                if (e.Stage != PzCountdownStage.Dispatching) throw new InvalidOperationException("Lifecycle dispatch is not owned.");
                e.Stage = succeeded ? PzCountdownStage.Completed : PzCountdownStage.Failed;
                e.Detail = succeeded ? "Lifecycle adapter confirmed completion." : "Lifecycle adapter reported failure.";
            }
        }
        public bool Cancel(string prefix, Guid token) {
            lock (gate) {
                Now(); Entry e = Owned(prefix, token);
                if (Terminal(e) || e.Stage == PzCountdownStage.Dispatching) return false;
                e.Stage = PzCountdownStage.Cancelled;
                e.Detail = "Countdown cancelled before lifecycle dispatch.";
                return true;
            }
        }
        // Admission closes, but owners remain until their worker confirms release.
        // Dispatching owners cannot be cancelled after their irreversible handoff.
        public void CloseAdmission() { lock (gate) { closing = true; } }
        public PzCountdownSnapshot Snapshot(string prefix, Guid token) {
            lock (gate) { long now = Now(); Entry e = Owned(prefix, token); ExpireQuery(e, now); return Copy(e, now); }
        }
        public bool Release(string prefix, Guid token) {
            lock (gate) {
                Now(); Entry e = Owned(prefix, token);
                if (!Terminal(e) || e.DeliveryToken != Guid.Empty) return false;
                entries.Remove(prefix); return true;
            }
        }
        public int OwnedCount { get { lock (gate) { return entries.Count; } } }
    }
}
