using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace Ecc {
    // Optional native callback. Classic and standalone fixtures have no desktop dependency.
    internal static class HistoryTiming {
        internal static readonly Action<string,long,bool> Report =
            AppDomain.CurrentDomain.GetData("Ecc.SamplerReport") as Action<string,long,bool>;
    }
    public enum ReadingQuality { Valid, Unavailable, Stale, Baseline, Stopped, Ambiguous }

    // One immutable scalar receipt per observed hardware cache. It owns no
    // snapshot, provider, Process, task, exception or history reference. Sharing
    // it across publications does not extend any native resource's lifetime.
    public sealed class HardwareSourceEvidence {
        private readonly System.Collections.Hashtable facts=new System.Collections.Hashtable();
        internal readonly double SourceSeconds;
        private static string Identity(System.Collections.IDictionary raw,string key) {
            Guid id;string text=raw[key] as string;
            if(!Guid.TryParseExact(text,"N",out id))throw new ArgumentException("Invalid hardware source identity.");return text;
        }
        private static long Clock(System.Collections.IDictionary raw,string key) {
            object value=raw[key];if(!(value is int||value is long)||Convert.ToInt64(value)<0)throw new ArgumentException("Invalid hardware source clock.");return Convert.ToInt64(value);
        }
        public HardwareSourceEvidence(System.Collections.IDictionary raw) {
            if(raw==null)throw new ArgumentNullException("raw");
            if(!(raw["sourceSeconds"] is double)||!PerformanceHistory.Finite((double)raw["sourceSeconds"])||(double)raw["sourceSeconds"]<0)throw new ArgumentException("Invalid hardware source time.");
            SourceSeconds=(double)raw["sourceSeconds"];
            foreach(string key in new[]{"cacheId","refreshId"})facts["hardware"+Char.ToUpperInvariant(key[0])+key.Substring(1)]=Identity(raw,key);
            long start=Clock(raw,"refreshStartedAtTicks"),end=Clock(raw,"refreshEndedAtTicks");if(end<start)throw new ArgumentException("Reversed hardware source call.");
            facts["hardwareRefreshStartedAtTicks"]=start;facts["hardwareRefreshEndedAtTicks"]=end;
            string status=raw["probeStatus"] as string;
            if(Array.IndexOf(new[]{"available","missing","invalid","outside_call","wrong_thread","wrong_owner","owner_unknown"},status)<0)throw new ArgumentException("Invalid hardware child status.");
            facts["hardwareProbeStatus"]=status;
            // Unavailable child evidence carries no borrowed global-latest IDs.
            if(status=="available") {
                foreach(string key in new[]{"probeOwnerId","probeCallId","probeId"})facts["hardware"+Char.ToUpperInvariant(key[0])+key.Substring(1)]=Identity(raw,key);
                long a=Clock(raw,"probeStartedAtTicks"),z=Clock(raw,"probeEndedAtTicks");if(a<start||z<a||z>end)throw new ArgumentException("Hardware child is outside its call.");
                facts["hardwareProbeStartedAtTicks"]=a;facts["hardwareProbeEndedAtTicks"]=z;
                string outcome=raw["probeOutcome"] as string;
                if(Array.IndexOf(new[]{"absent","valid","partial","unsupported","malformed","nonzero","timeout","failed","cancelled","not_started","cleanup_pending","cleanup_returned"},outcome)<0)throw new ArgumentException("Invalid hardware child outcome.");
                facts["hardwareProbeOutcome"]=outcome;
                foreach(string key in new[]{"probeRetainedAtReturn","probeApplied"}){if(!(raw[key] is bool))throw new ArgumentException("Invalid hardware child flag.");facts["hardware"+Char.ToUpperInvariant(key[0])+key.Substring(1)]=raw[key];}
            }
        }
        internal System.Collections.IDictionary Capture(string role,string attempt) {
            var copy=new System.Collections.Hashtable(facts);copy["hardwareSourceStatus"]="available";copy["hardwareMetricRole"]=role;
            copy["hardwareOverallAttemptId"]=attempt;copy["hardwareSourceSeconds"]=SourceSeconds;return copy;
        }
    }

    public sealed class MetricReading {
        public readonly string Name;
        public readonly double? Value;
        public readonly ReadingQuality Quality;
        public readonly double SourceSeconds;
        // Optional measured coverage, distinct from publication time. Point
        // readings retain their existing constructor and continuity semantics.
        public readonly double? IntervalStartSeconds;
        public MetricReading(string name, double? value, ReadingQuality quality, double sourceSeconds)
            : this(name,value,quality,sourceSeconds,null) { }
        public MetricReading(string name, double? value, ReadingQuality quality, double sourceSeconds, double? intervalStartSeconds) {
            if (String.IsNullOrWhiteSpace(name) || name.Length > 96) throw new ArgumentException("Metric name must contain 1 to 96 characters.");
            if (!Enum.IsDefined(typeof(ReadingQuality), quality)) throw new ArgumentException("Unknown reading quality.");
            if (!PerformanceHistory.Finite(sourceSeconds) || sourceSeconds < 0) throw new ArgumentException("Invalid source time.");
            if (value.HasValue && !PerformanceHistory.Finite(value.Value)) throw new ArgumentException("Metric values must be finite.");
            if (quality == ReadingQuality.Valid && !value.HasValue) throw new ArgumentException("A valid reading requires a value.");
            if (quality != ReadingQuality.Valid && quality != ReadingQuality.Stale && value.HasValue) throw new ArgumentException("Unavailable/status readings must not invent numeric values.");
            if(intervalStartSeconds.HasValue && (quality!=ReadingQuality.Valid || !PerformanceHistory.Finite(intervalStartSeconds.Value) || intervalStartSeconds.Value<0 || intervalStartSeconds.Value>=sourceSeconds))
                throw new ArgumentException("A measured interval requires valid coverage before its source time.");
            Name = name; Value = value; Quality = quality; SourceSeconds = sourceSeconds; IntervalStartSeconds=intervalStartSeconds;
        }
    }

    public sealed class PerformanceSample {
        public readonly DateTime Utc;
        public readonly double Seconds;
        public readonly string Generation;
        private readonly MetricReading[] readings;
        private readonly HardwareSourceEvidence hardwareSource;
        private readonly string hardwareAttempt;
        public PerformanceSample(DateTime utc, double seconds, string generation, MetricReading[] values) {
            if (utc.Kind != DateTimeKind.Utc) throw new ArgumentException("Display time must be UTC.");
            if (!PerformanceHistory.Finite(seconds) || seconds < 0) throw new ArgumentException("Invalid monotonic sample time.");
            if (generation == null || generation.Length > 128) throw new ArgumentException("Invalid runtime generation.");
            if (values == null || values.Length == 0 || values.Length > 128) throw new ArgumentException("Samples require 1 to 128 readings.");
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (var value in values) {
                if (value == null || !names.Add(value.Name)) throw new ArgumentException("Null or duplicate metric reading.");
                if (value.SourceSeconds > seconds) throw new ArgumentException("Measurement cannot be newer than its observation.");
            }
            Utc = utc; Seconds = seconds; Generation = generation; readings = (MetricReading[])values.Clone();
        }
        public MetricReading[] Readings { get { return (MetricReading[])readings.Clone(); } }
        public MetricReading Find(string name) {
            var report = HistoryTiming.Report;
            if (report == null) return FindCore(name);
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                var value = FindCore(name);
                failed = false;
                return value;
            } finally { report("Sampler.PerformanceHistory", started, failed); }
        }
        private MetricReading FindCore(string name) {
            foreach (var reading in readings) if (String.Equals(reading.Name, name, StringComparison.Ordinal)) return reading;
            return null;
        }
        private PerformanceSample(PerformanceSample sample,HardwareSourceEvidence source,string attempt) {
            Utc=sample.Utc;Seconds=sample.Seconds;Generation=sample.Generation;readings=sample.readings;hardwareSource=source;hardwareAttempt=attempt;
        }
        internal HardwareSourceEvidence HardwareSource {get{return hardwareSource;}}
        internal string HardwareAttempt {get{return hardwareAttempt;}}
        internal static string HardwareRole(string metric) {
            switch(metric){case "cpu.temperature.celsius":return "cpu_temperature";case "gpu.percent":case "gpu.temperature.celsius":case "vram.used.gib":case "vram.total.gib":return "gpu_field";default:return null;}
        }
        // Optional attachment is transactional: preserve this original immutable
        // sample on failure. The caller fences diagnostics before admission. The
        // clone shares the already private immutable reading array, not a caller
        // array; values, intervals, chronology and validation stay unchanged.
        public PerformanceSample WithHardwareSource(HardwareSourceEvidence source,string overallAttemptId) {
            Guid id;if(source==null||!Guid.TryParseExact(overallAttemptId,"N",out id))throw new ArgumentException("Invalid hardware publication link.");
            int count=0;foreach(var reading in readings)if(HardwareRole(reading.Name)!=null){if(reading.SourceSeconds!=source.SourceSeconds)throw new ArgumentException("Hardware source does not match this publication.");count++;}
            if(count!=5)throw new ArgumentException("Hardware publication requires all five prepared fields.");
            return new PerformanceSample(this,source,overallAttemptId);
        }
        // Called on retained query windows, never by resampling a provider or
        // consulting mutable global helper health. This is admission provenance,
        // not device measurement age, helper ownership now or screen presentation.
        public System.Collections.IDictionary CaptureHardwareSource(string metric) {
            string role=HardwareRole(metric);
            if(role==null)return new System.Collections.Hashtable{{"hardwareSourceStatus","not_applicable"}};
            if(hardwareSource==null||Find(metric)==null)return new System.Collections.Hashtable{{"hardwareSourceStatus","missing"}};
            return hardwareSource.Capture(role,hardwareAttempt);
        }
    }

    public sealed class MetricObservation {
        public readonly string Generation;
        public readonly DateTime Utc;
        public readonly double Seconds;
        public readonly MetricReading Reading;
        public readonly bool BreakBefore;
        public MetricObservation(PerformanceSample sample, MetricReading reading, bool breakBefore) {
            Utc = sample.Utc; Seconds = sample.Seconds; Generation = sample.Generation; Reading = reading; BreakBefore = breakBefore;
        }
    }

    public sealed class MetricBucket {
        public readonly double StartSeconds, EndSeconds;
        public readonly int Observations, ValidObservations;
        public readonly double? Minimum, Maximum, First, Last;
        public readonly bool HasGap;
        internal MetricBucket(double start, double end, List<MetricObservation> points) {
            StartSeconds = start; EndSeconds = end; Observations = points.Count;
            double min = Double.MaxValue, max = Double.MinValue; double? first = null, last = null;
            int valid = 0; bool gap = points.Count == 0;
            foreach (var point in points) {
                if (point.BreakBefore || point.Reading.Quality != ReadingQuality.Valid) gap = true;
                if (point.Reading.Quality != ReadingQuality.Valid) continue;
                double value = point.Reading.Value.Value;
                min = Math.Min(min, value); max = Math.Max(max, value); valid++;
                if (!first.HasValue) first = value; last = value;
            }
            ValidObservations = valid; First = first; Last = last; HasGap = gap;
            Minimum = valid == 0 ? (double?)null : min; Maximum = valid == 0 ? (double?)null : max;
        }
    }

    public sealed class MetricWindow {
        public readonly double StartSeconds, EndSeconds;
        public readonly int ObservedCount, ValidObservedCount, MeasurementCount;
        public readonly double? Minimum, Maximum, Mean, LatestValidValue;
        public readonly MetricReading LastObserved;
        public readonly PerformanceSample LastSample;
        public readonly double? LastObservationAgeSeconds, LastMeasurementAgeSeconds, LatestValidMeasurementAgeSeconds;
        public readonly bool TrailingGap;
        private readonly MetricObservation[] observations;
        private readonly MetricBucket[] buckets;
        // Keep the exact deduplicated candidate's immutable scalar receipt, not
        // another sample/reading/window or the latest global helper state. The
        // native selection below already excludes old/duplicate sources; later
        // observations must not rewrite that earlier candidate's publication.
        private readonly HardwareSourceEvidence selectedHardwareSource;
        private readonly string selectedHardwareAttempt,selectedHardwareRole;
        private readonly double? selectedObservationSeconds,selectedSourceSeconds;
        public System.Collections.IDictionary CaptureLatestValidSource() {
            bool selected=selectedSourceSeconds.HasValue;
            // Candidate quality is the stored Valid reading admitted by the
            // existing selection, not freshness of the latest display sample.
            var result=new System.Collections.Hashtable{{"status",selected?"available":"waiting"},{"quality",selected?"valid":"waiting"},
                {"readingQuality",selected?"valid":null},{"querySeconds",EndSeconds},{"observationSeconds",selectedObservationSeconds},{"sourceSeconds",selectedSourceSeconds},
                {"observationAgeSeconds",selected?(object)(EndSeconds-selectedObservationSeconds.Value):null},{"lastNumericSourceAgeSeconds",selected?(object)(EndSeconds-selectedSourceSeconds.Value):null},{"latestValidSourceAgeSeconds",LatestValidMeasurementAgeSeconds}};
            result["hardwareSourceStatus"]=!selected?"not_assessed":selectedHardwareRole==null?"not_applicable":selectedHardwareSource==null?"missing":"available";
            if(selected&&selectedHardwareRole!=null&&selectedHardwareSource!=null)foreach(System.Collections.DictionaryEntry pair in selectedHardwareSource.Capture(selectedHardwareRole,selectedHardwareAttempt))result[pair.Key]=pair.Value;
            return result; // Detached scalars; no provider call or retained mutable dictionary.
        }
        // Passive owner counts avoid the public array getters, which deliberately
        // clone their contents. Counts are references, not distinct samples or bytes.
        internal int RetainedObservations { get { return observations.Length; } }
        internal int RetainedBuckets { get { return buckets.Length; } }
        public MetricObservation[] Observations { get { return (MetricObservation[])observations.Clone(); } }
        public MetricBucket[] Buckets { get { return (MetricBucket[])buckets.Clone(); } }
        public double ObservedValidFraction { get { return ObservedCount == 0 ? 0 : (double)ValidObservedCount / ObservedCount; } }
        internal MetricWindow(double start, double now, PerformanceSample[] samples, string metric, int budget, double gapSeconds) {
            StartSeconds = start; EndSeconds = now; ObservedCount = samples.Length;
            var points = new List<MetricObservation>(); var sources = new HashSet<double>();
            double min = Double.MaxValue, max = Double.MinValue, mean = 0; int valid = 0, measurements = 0;
            double? latest = null; PerformanceSample previous = null;
            PerformanceSample selectedSample=null;double? selectedAt=null;
            foreach (var sample in samples) {
                var reading = sample.Find(metric) ?? new MetricReading(metric, null, ReadingQuality.Unavailable, sample.Seconds);
                bool discontinuity = previous == null || previous.Generation != sample.Generation || sample.Seconds - previous.Seconds > gapSeconds ||
                    Math.Abs((sample.Utc - previous.Utc).TotalSeconds - (sample.Seconds - previous.Seconds)) > 2;
                if (previous != null && (previous.Find(metric) == null || previous.Find(metric).Quality != ReadingQuality.Valid)) discontinuity = true;
                points.Add(new MetricObservation(sample, reading, discontinuity)); previous = sample;
                if (reading.Quality != ReadingQuality.Valid) continue;
                valid++;
                // Repeated hardware snapshots and measurements preceding this window do not inflate statistics.
                if (reading.SourceSeconds < start || !sources.Add(reading.SourceSeconds)) continue;
                double value = reading.Value.Value; measurements++;
                min = Math.Min(min, value); max = Math.Max(max, value);
                mean = mean * ((double)(measurements - 1) / measurements) + value / measurements;
                latest = value;
                selectedSample=sample;selectedAt=reading.SourceSeconds;
                LatestValidMeasurementAgeSeconds = now - reading.SourceSeconds;
            }
            observations = points.ToArray(); ValidObservedCount = valid; MeasurementCount = measurements;
            Minimum = measurements == 0 ? (double?)null : min; Maximum = measurements == 0 ? (double?)null : max;
            Mean = measurements == 0 ? (double?)null : mean; LatestValidValue = latest;
            if(selectedSample!=null){
                selectedObservationSeconds=selectedSample.Seconds;selectedSourceSeconds=selectedAt;
                selectedHardwareRole=PerformanceSample.HardwareRole(metric);
                if(selectedHardwareRole!=null){selectedHardwareSource=selectedSample.HardwareSource;selectedHardwareAttempt=selectedSample.HardwareAttempt;}
            }
            if (samples.Length != 0) {
                LastSample = samples[samples.Length - 1];
                LastObserved = observations[observations.Length - 1].Reading;
                LastObservationAgeSeconds = now - samples[samples.Length - 1].Seconds;
                if (LastObserved.Value.HasValue) LastMeasurementAgeSeconds = now - LastObserved.SourceSeconds;
            }
            TrailingGap = samples.Length == 0 || LastObservationAgeSeconds > gapSeconds;
            var groups = new List<MetricObservation>[budget];
            for (int i = 0; i < budget; i++) groups[i] = new List<MetricObservation>();
            double width = (now - start) / budget;
            foreach (var point in observations) {
                int index = Math.Min(budget - 1, (int)((point.Seconds - start) / width));
                groups[Math.Max(0, index)].Add(point);
            }
            buckets = new MetricBucket[budget];
            for (int i = 0; i < budget; i++) buckets[i] = new MetricBucket(start + i * width, start + (i + 1) * width, groups[i]);
        }
    }

    // A caller-owned, single-use scalar receipt. It retains neither the store,
    // timeline/sample nor an exception. Capture after the call returns/throws;
    // unfinished or reused receipts must never be treated as fresh admission.
    public sealed class HistoryAppendObservation {
        internal readonly string Owner;
        internal int Used;
        internal long Started,Requested,Acquired,Ended;
        internal DateTime StartedUtc,EndedUtc;
        internal volatile bool Finished,Invalid;
        internal bool AdvanceReturned;
        internal bool? Accepted,Changed,Overwritten,Created,ClockAdvanced;
        internal int? Timelines;
        internal long? ExpiredSamples,ExpiredTimelines;
        internal double? Age;
        internal string Reason="not_started",Phase="not_started",Error="none";
        private readonly string attempt=Guid.NewGuid().ToString("N");
        internal HistoryAppendObservation(string owner){Owner=owner;}
        public Dictionary<string,object> Capture() {
            if(Invalid)return new Dictionary<string,object>{{"status","invalid"}};
            if(!Finished)return new Dictionary<string,object>{{"status","not_completed"}};
            return new Dictionary<string,object>{{"status","available"},{"ownerId",Owner},{"attemptId",attempt},{"reason",Reason},{"phase",Phase},{"errorType",Error},{"accepted",Accepted},
                {"retainedReferencesChanged",Changed},{"clockAdvanced",ClockAdvanced},{"overwritten",Overwritten},{"createdTimeline",Created},{"timelinesAtDecision",Timelines},{"expiredSamples",ExpiredSamples},{"expiredTimelines",ExpiredTimelines},{"sampleAgeAtAdvanceSeconds",Age},
                {"advanceReturned",AdvanceReturned},{"startedAtUtc",StartedUtc.ToString("o")},{"endedAtUtc",EndedUtc.ToString("o")},{"startedAtTicks",Started},{"endedAtTicks",Ended},
                {"callingManagedThreadId",thread},{"executionMs",(Ended-Started)*1000.0/Stopwatch.Frequency},{"storeLockWaitMs",Acquired==0?null:(object)((Acquired-Requested)*1000.0/Stopwatch.Frequency)},
                {"storeExecutionMs",Acquired==0?null:(object)((storeEnded-Acquired)*1000.0/Stopwatch.Frequency)}};
        }
        internal int thread;internal long storeEnded;
    }
    public sealed class PerformanceHistory {
        private sealed class Ring {
            internal readonly PerformanceSample[] Values;
            internal int Head, Count;
            internal Ring(int capacity) { Values = new PerformanceSample[capacity]; }
            internal PerformanceSample At(int offset) { return Values[(Head + offset) % Values.Length]; }
            internal int Prune(double cutoff) {
                int removed=0;while (Count > 0 && At(0).Seconds < cutoff) { Values[Head] = null; Head = (Head + 1) % Values.Length; Count--; removed++; }
                return removed;
            }
            internal bool Add(PerformanceSample sample) {
                bool overwritten=Count==Values.Length;
                if (overwritten) { Values[Head] = null; Head = (Head + 1) % Values.Length; Count--; }
                Values[(Head + Count) % Values.Length] = sample; Count++;return overwritten;
            }
        }
        private readonly object gate = new object();
        private readonly Dictionary<string, Ring> timelines = new Dictionary<string, Ring>(StringComparer.Ordinal);
        private double lastNow = -1;
        // This store owns only scalar lifetime observations. Keep admission,
        // expiry and capacity overwrite separate; removed array references are
        // not evidence that GC or native memory has physically been released.
        private readonly string retentionOwner=Guid.NewGuid().ToString("N");
        private long appendAttempts,accepted,refusedExpired,refusedTimelineLimit,rejectedOrder;
        private long expiredSamples,overwrittenSamples,expiredTimelines,createdTimelines;
        public readonly int Capacity, TimelineLimit;
        public readonly double RetentionSeconds;
        public PerformanceHistory() : this(1024, 1800, 65) { }
        public PerformanceHistory(int capacity, double retentionSeconds, int timelineLimit) {
            if (capacity < 2 || capacity > 4096 || !Finite(retentionSeconds) || retentionSeconds <= 0 || retentionSeconds > 1800 || timelineLimit < 1 || timelineLimit > 129)
                throw new ArgumentException("History bounds exceeded.");
            Capacity = capacity; RetentionSeconds = retentionSeconds; TimelineLimit = timelineLimit;
        }
        internal static bool Finite(double value) { return !Double.IsNaN(value) && !Double.IsInfinity(value); }
        public static double NowSeconds { get { return (double)Stopwatch.GetTimestamp() / Stopwatch.Frequency; } }
        private void Advance(double now) {
            if (!Finite(now) || now < 0) throw new ArgumentException("Invalid monotonic history time.");
            // Callers capture time before taking this lock. A concurrent reader must not
            // make an otherwise ordered producer fail just because it acquired the lock first.
            if (now <= lastNow) return;
            lastNow = now; var expired = new List<string>();
            foreach (var pair in timelines) { expiredSamples+=pair.Value.Prune(lastNow - RetentionSeconds); if (pair.Value.Count == 0) expired.Add(pair.Key); }
            foreach (var key in expired) { timelines.Remove(key);expiredTimelines++; }
        }
        public bool TryAppend(string timeline, PerformanceSample sample) {
            return TryAppendCore(timeline,sample,null);
        }
        public HistoryAppendObservation CreateAppendObservation(){return new HistoryAppendObservation(retentionOwner);}
        public bool TryAppendObserved(string timeline,PerformanceSample sample,HistoryAppendObservation observation) {
            // A bad/reused/foreign observer is ignored, never a new functional
            // refusal. The old bool API remains allocation/timing-free here.
            if(observation!=null && (observation.Owner!=retentionOwner || System.Threading.Interlocked.CompareExchange(ref observation.Used,1,0)!=0)){observation.Invalid=true;observation=null;}
            return TryAppendCore(timeline,sample,observation);
        }
        private bool TryAppendCore(string timeline, PerformanceSample sample,HistoryAppendObservation observation) {
            if(observation!=null){observation.Started=Stopwatch.GetTimestamp();observation.StartedUtc=DateTime.UtcNow;observation.thread=System.Threading.Thread.CurrentThread.ManagedThreadId;observation.Reason="invalid_input";observation.Phase="validation";observation.Changed=false;}
            try{
            if (String.IsNullOrWhiteSpace(timeline) || timeline.Length > 96 || sample == null) throw new ArgumentException("Invalid timeline/sample.");
            if(observation!=null){observation.Requested=Stopwatch.GetTimestamp();observation.Reason="unexpected_failure";observation.Phase="lock_wait";}
            lock (gate) {
                long expiredBefore=expiredSamples,timelinesBefore=expiredTimelines,createdBefore=createdTimelines,acceptedBefore=accepted;
                double clockBefore=lastNow;
                if(observation!=null){observation.Acquired=Stopwatch.GetTimestamp();observation.Phase="advance";observation.Changed=null;}
                try{
                Advance(sample.Seconds);appendAttempts++; Ring ring;
                if(observation!=null){observation.AdvanceReturned=true;observation.Phase="admission";}
                if (sample.Seconds < lastNow - RetentionSeconds) {refusedExpired++;if(observation!=null){observation.Reason="expired";observation.Accepted=false;}return false;}
                if (!timelines.TryGetValue(timeline, out ring)) {
                    if (timelines.Count == TimelineLimit) {refusedTimelineLimit++;if(observation!=null){observation.Reason="timeline_limit";observation.Accepted=false;}return false;}
                    ring = new Ring(Capacity); timelines.Add(timeline, ring);createdTimelines++;
                }
                if (ring.Count > 0 && ring.At(ring.Count - 1).Seconds >= sample.Seconds) {rejectedOrder++;if(observation!=null)observation.Reason="out_of_order";throw new ArgumentException("Timeline observations must be strictly ordered.");}
                bool overwritten=ring.Add(sample);if(overwritten)overwrittenSamples++;accepted++;
                if(observation!=null){observation.Reason="accepted";observation.Accepted=true;observation.Overwritten=overwritten;}return true;
                }finally{
                    // Copy this call's deltas while still owning the store lock.
                    // Never subtract global counters after a concurrent caller
                    // could prune/append. No sink or callback runs under gate.
                    if(observation!=null){
                        observation.ExpiredSamples=expiredSamples-expiredBefore;observation.ExpiredTimelines=expiredTimelines-timelinesBefore;observation.Created=createdTimelines>createdBefore;observation.Timelines=timelines.Count;
                        // Reference mutation excludes diagnostic counters and
                        // this logical clock, which a refusal can still advance.
                        observation.ClockAdvanced=lastNow>clockBefore;
                        if(observation.AdvanceReturned){observation.Age=Math.Max(0.0,lastNow-sample.Seconds);observation.Changed=expiredSamples>expiredBefore || expiredTimelines>timelinesBefore || createdTimelines>createdBefore || accepted>acceptedBefore;}
                        observation.storeEnded=Stopwatch.GetTimestamp();
                    }
                }
            }
            }catch(Exception failure){if(observation!=null){observation.Error=failure is OperationCanceledException?"cancelled":failure is ArgumentException?"argument":"other";}throw;}
            finally{if(observation!=null){observation.Ended=Stopwatch.GetTimestamp();observation.EndedUtc=DateTime.UtcNow;observation.Finished=true;}}
        }
        // The desktop needs just the newest immutable sample. Never wait behind a writer.
        public PerformanceSample TryLatest(string timeline) {
            if (String.IsNullOrEmpty(timeline) || !System.Threading.Monitor.TryEnter(gate)) return null;
            try {
                Ring ring;
                return timelines.TryGetValue(timeline, out ring) && ring.Count > 0 ? ring.At(ring.Count - 1) : null;
            } finally { System.Threading.Monitor.Exit(gate); }
        }
        public PerformanceSample[] Snapshot(string timeline, double now, double windowSeconds) {
            if (String.IsNullOrWhiteSpace(timeline) || timeline.Length > 96 || !Finite(windowSeconds) || windowSeconds <= 0 || windowSeconds > RetentionSeconds) throw new ArgumentException("Invalid history window.");
            lock (gate) {
                Advance(now); Ring ring;
                if (!timelines.TryGetValue(timeline, out ring)) return new PerformanceSample[0];
                var samples = new List<PerformanceSample>();
                for (int i = 0; i < ring.Count; i++) if (ring.At(i).Seconds >= now - windowSeconds && ring.At(i).Seconds <= now) samples.Add(ring.At(i));
                return samples.ToArray();
            }
        }
        public MetricWindow Query(string timeline, string metric, double now, double windowSeconds, int pointBudget, double gapSeconds) {
            if (String.IsNullOrWhiteSpace(metric) || metric.Length > 96 || pointBudget < 1 || pointBudget > 2048 || !Finite(gapSeconds) || gapSeconds <= 0) throw new ArgumentException("Invalid graph query.");
            // Copy under lock; bucket/statistic computation does not hold the writer lock.
            var samples = Snapshot(timeline, now, windowSeconds);
            return new MetricWindow(now - windowSeconds, now, samples, metric, pointBudget, gapSeconds);
        }
        public int TimelineCount(double now) { lock (gate) { Advance(now); return timelines.Count; } }
        // Passive, nonwaiting snapshot on either recorder/UI caller. Never call
        // Advance here: observation must not evict data or manufacture freshness.
        // Age refers to the last logical history advance, not the wall clock or
        // recording time. Empty/unadvanced owners retain unknown (null) ages.
        public Dictionary<string,object> GetDiagnosticRetention() {
            if(!System.Threading.Monitor.TryEnter(gate))return null;
            try {
                DateTime started=DateTime.UtcNow;long at=Stopwatch.GetTimestamp();
                int samples=0;double? oldest=null,newest=null;
                foreach(var ring in timelines.Values){
                    samples+=ring.Count;if(ring.Count==0)continue;
                    double first=ring.At(0).Seconds,last=ring.At(ring.Count-1).Seconds;
                    if(!oldest.HasValue || first<oldest.Value)oldest=first;
                    if(!newest.HasValue || last>newest.Value)newest=last;
                }
                var health=new Dictionary<string,object>{{"ownerId",retentionOwner},
                    {"appendAttempts",appendAttempts},{"accepted",accepted},{"refusedExpired",refusedExpired},{"refusedTimelineLimit",refusedTimelineLimit},{"rejectedOrder",rejectedOrder},
                    {"expiredSamples",expiredSamples},{"overwrittenSamples",overwrittenSamples},{"expiredTimelines",expiredTimelines},{"createdTimelines",createdTimelines},
                    {"lastAdvanceSeconds",lastNow<0?null:(object)lastNow},{"oldestSampleSeconds",oldest},{"newestSampleSeconds",newest},
                    {"oldestAgeAtAdvanceSeconds",oldest.HasValue?(object)(lastNow-oldest.Value):null},{"newestAgeAtAdvanceSeconds",newest.HasValue?(object)(lastNow-newest.Value):null},
                    {"startedAtUtc",started.ToString("o")},{"endedAtUtc",DateTime.UtcNow.ToString("o")},
                    {"snapshotMs",(Stopwatch.GetTimestamp()-at)*1000.0/Stopwatch.Frequency},{"callingManagedThreadId",System.Threading.Thread.CurrentThread.ManagedThreadId}};
                return new Dictionary<string,object>{{"timelines",timelines.Count},{"samples",samples},{"capacityPerTimeline",Capacity},{"timelineLimit",TimelineLimit},{"retentionSeconds",RetentionSeconds},{"retentionHealth",health}};
            } finally { System.Threading.Monitor.Exit(gate); }
        }
        public int SampleCount(double now) { lock (gate) { Advance(now); int count = 0; foreach (var ring in timelines.Values) count += ring.Count; return count; } }
    }
}
