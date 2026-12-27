using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.ExceptionServices;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace Ecc {
    // Queries run only during an explicit UI refresh, never during painting or on a new worker.
    public sealed class PerformanceGraph : Control {
        private MetricWindow window;
        private MetricWindow secondaryWindow;
        private MetricWindow tertiaryWindow;
        public string TertiaryMetric { get; private set; }
        public string TertiaryCaption { get; private set; }
        public string TertiaryUnit { get; private set; }
        public string TertiaryCapacityMetric { get; private set; }
        private double tertiaryFixedMaximum;
        public double TertiaryMaximum { get; private set; }
        public string TertiaryAxisDescription { get; private set; }
        public Color TertiaryColor = Color.DeepSkyBlue;
        public string TertiaryCurrentText { get { return ReadingText(tertiaryWindow,tertiaryWindow==null?null:tertiaryWindow.LastObserved,1,TertiaryUnit); } }
        public void SetTertiary(string metric,string caption,string unit,double maximum,string capacityMetric) {
            if(SecondaryMetric==null || String.IsNullOrWhiteSpace(metric) || String.IsNullOrWhiteSpace(caption) || String.IsNullOrWhiteSpace(unit) || !PerformanceHistory.Finite(maximum) || maximum<0)
                throw new ArgumentException("Invalid third graph definition");
            if(detail!=null || detailCleanup!=null)ReleaseDetail();
            TertiaryMetric=metric;TertiaryCaption=caption;TertiaryUnit=unit;tertiaryFixedMaximum=maximum;TertiaryCapacityMetric=capacityMetric;tertiaryWindow=null;bindingRevision++;tertiaryRevision=0;Invalidate();
        }
        public string SecondaryMetric { get; private set; }
        public string SecondaryCaption { get; private set; }
        public string SecondaryUnit { get; private set; }
        public double SecondaryMaximum { get; private set; }
        private double secondaryFixedMaximum;
        public bool SharedRateScale { get; private set; }
        private double secondaryDivisor=1;
        public Color SecondaryColor = Color.Orange;
        public string SecondaryCurrentText { get { return ReadingText(secondaryWindow, secondaryWindow == null ? null : secondaryWindow.LastObserved, secondaryDivisor, SecondaryUnit); } }
        public void SetRatePair(string metric,string caption) {
            SetSecondary(metric,caption,Unit,1);
            SharedRateScale=true;secondaryDivisor=Divisor;secondaryFixedMaximum=0;
            // SetSecondary may synchronously notify an Invalidated handler that
            // refreshes fields before these final shared-scale settings change.
            bindingRevision++;
        }
        public void RebindRatePair(string metric,string caption,string pairedMetric,string pairedCaption) {
            if(Metric==metric && Caption==caption && SecondaryMetric==pairedMetric && SecondaryCaption==pairedCaption)return;
            Rebind(metric,caption);SetRatePair(pairedMetric,pairedCaption);
        }
        public void SetSecondary(string metric, string caption, string unit, double maximum) {
            if(String.IsNullOrWhiteSpace(metric) || String.IsNullOrWhiteSpace(caption) || String.IsNullOrWhiteSpace(unit) || !PerformanceHistory.Finite(maximum) || maximum<=0)
                throw new ArgumentException("Invalid secondary graph definition");
            if(detail!=null || detailCleanup!=null)ReleaseDetail();
            SecondaryMetric=metric;SecondaryCaption=caption;SecondaryUnit=unit;SecondaryMaximum=maximum;secondaryFixedMaximum=maximum;secondaryDivisor=1;SharedRateScale=false;secondaryWindow=null;bindingRevision++;secondaryRevision=0;Invalidate();
        }
        private PerformanceHistory history;
        private Form detail;
        public Color TextColor=Color.Gainsboro, MutedColor=Color.SlateGray, GridColor=Color.FromArgb(45,58,73);
        public void ApplyPalette(Color background,Color text,Color muted,Color grid) {
            BackColor=background;TextColor=text;MutedColor=muted;GridColor=grid;
            if(HasDetail){detail.BackColor=background;foreach(Control child in detail.Controls){var graph=child as PerformanceGraph;if(graph!=null)graph.ApplyPalette(background,text,muted,grid);}}
            Invalidate();
        }
        public readonly string Timeline, Unit;
        public string Metric { get; private set; }
        public string Caption { get; private set; }
        public readonly double Divisor, FixedMaximum;
        public readonly bool Expanded;
        public string SummaryText { get; private set; }
        public double PlotMaximum { get; private set; }
        public string AxisDescription { get; private set; }
        public string RelatedReadingsText { get; private set; }
        private bool IsProfileDisk {get{return Timeline.StartsWith("profile:",StringComparison.Ordinal) &&
            (Metric=="disk.read.bytes_per_second" || Metric=="disk.write.bytes_per_second");}}
        // Negative means normal display. Zero means retry verification is underway.
        public Func<int> ProfileDiskRetrySeconds {get;set;}
        private int retrySeconds=-1;
        private void DrawProfileDiskIntervals(Graphics graphics,Rectangle plot) {
            double duration=window.EndSeconds-window.StartSeconds;
            double previousEnd=Double.NaN;
            float previousY=0;
            string previousGeneration=null;
            using(var pen=new Pen(ForeColor,Expanded?2f:1.5f)){
                foreach(var observation in window.Observations){
                    var reading=observation.Reading;
                    if(reading.Quality!=ReadingQuality.Valid || !reading.Value.HasValue){
                        // Baseline may mean delivery is pending. A later certified
                        // interval can cover that time; actual unavailable data
                        // still breaks the line immediately.
                        if(reading.Quality!=ReadingQuality.Baseline)previousEnd=Double.NaN;
                        continue;
                    }
                    double end=reading.SourceSeconds;
                    double start=reading.IntervalStartSeconds ?? end;
                    if(end<window.StartSeconds || start>window.EndSeconds)continue;
                    start=Math.Max(start,window.StartSeconds);end=Math.Min(end,window.EndSeconds);
                    float left=plot.Left+(float)((start-window.StartSeconds)/duration*plot.Width);
                    float right=plot.Left+(float)((end-window.StartSeconds)/duration*plot.Width);
                    float y=plot.Bottom-(float)(Math.Max(0,Math.Min(1,reading.Value.Value/PlotMaximum))*plot.Height);
                    // Each rate describes only its certified capture window.
                    // Do not stretch it into baseline, unavailable or later gaps.
                    if(reading.IntervalStartSeconds.HasValue){
                        // Join only contiguous certified windows from the same
                        // runtime. A restart or unavailable interval breaks it.
                        if(Math.Abs(previousEnd-start)<0.000001 && previousGeneration==observation.Generation)
                            graphics.DrawLine(pen,left,previousY,left,y);
                        graphics.DrawLine(pen,left,y,right,y);
                        previousEnd=end;previousY=y;previousGeneration=observation.Generation;
                    }
                    else graphics.DrawEllipse(pen,right-1,y-1,2,2);
                }
            }
        }
        private double? FreshValue(string metric,double now) {
            if(window==null || window.TrailingGap || window.LastSample==null)return null;
            var reading=window.LastSample.Find(metric);
            return reading!=null && reading.Quality==ReadingQuality.Valid && now-reading.SourceSeconds<=6 ? reading.Value : null;
        }
        private string MemorySummary(string prefix,double now) {
            var used=FreshValue(prefix+".used.gib",now);var total=FreshValue(prefix+".total.gib",now);
            if(!used.HasValue||!total.HasValue||total.Value<=0)return "Used / total unavailable";
            var result=used.Value.ToString("0.#")+" / "+total.Value.ToString("0.#")+" GiB";
            if(prefix=="ram") {var free=FreshValue("ram.available.gib",now);if(free.HasValue)result+="; "+free.Value.ToString("0.#")+" free";}
            return result;
        }
        public bool HasDetail { get { return detail != null && !detail.IsDisposed; } }
        public Action<Form> OpenInWorkspace {get;set;}
        public int WindowMinutes { get { return Expanded ? 30 : 10; } }
        // Reserve actual plot space independently of legends/time labels.
        public int MinimumCompactHeight { get { return Math.Max(20,Font.Height+4)+5+84+Math.Max(15,Font.Height+2)+3; } }
        public Rectangle CompactPlotBounds {
            get {
                int top=Math.Max(20,Font.Height+4)+5;
                return new Rectangle(8,top,Math.Max(1,Width-16),Math.Max(1,Height-top-Math.Max(15,Font.Height+2)));
            }
        }
        private static string CompactValue(string value) {
            return value.Replace("Waiting for samples","Waiting").Replace(" %","%").Replace(" \u00b0C","\u00b0C").Replace(" GiB","GiB").Replace(" KiB/s","KiB/s").Replace(" MiB","MiB");
        }
        private void DrawCompactHeading(Graphics g,Rectangle bounds) {
            string primary=Caption+" "+CompactValue(CurrentText);
            var labels=new System.Collections.Generic.List<string>();
            var colors=new System.Collections.Generic.List<Color>();
            labels.Add(primary);colors.Add(SecondaryMetric==null?TextColor:ForeColor);
            if(SecondaryMetric!=null){labels.Add((SecondaryCaption=="Temperature"?"Temp":SecondaryCaption)+" "+CompactValue(SecondaryCurrentText));colors.Add(SecondaryColor);}
            if(TertiaryMetric!=null){labels.Add(TertiaryCaption+" "+CompactValue(TertiaryCurrentText));colors.Add(TertiaryColor);}
            const TextFormatFlags flags=TextFormatFlags.SingleLine|TextFormatFlags.NoPadding;
            if(retrySeconds>=0 && CurrentText.StartsWith("Reconnecting",StringComparison.Ordinal) &&
                TextRenderer.MeasureText(g,primary,Font,new Size(Int32.MaxValue,bounds.Height),flags).Width+2>bounds.Width){
                primary=(Metric=="disk.read.bytes_per_second"?"Read":"Write")+" Reconnecting";
                if(TextRenderer.MeasureText(g,primary,Font,new Size(Int32.MaxValue,bounds.Height),flags).Width+2>bounds.Width)
                    primary="Reconnecting";
                labels[0]=primary;
            }
            int gap=10,total=gap*(labels.Count-1);
            var widths=new int[labels.Count];
            for(int i=0;i<labels.Count;i++){widths[i]=TextRenderer.MeasureText(g,labels[i],Font,new Size(Int32.MaxValue,bounds.Height),flags).Width+2;total+=widths[i];}
            if(labels.Count==1 && !String.IsNullOrEmpty(SummaryText)){
                string full=primary+"  "+SummaryText;
                if(TextRenderer.MeasureText(g,full,Font,new Size(Int32.MaxValue,bounds.Height),flags).Width<=bounds.Width)labels[0]=full;
                widths[0]=bounds.Width;
            }
            int x=bounds.Left;
            for(int i=0;i<labels.Count;i++){
                int width=total<=bounds.Width?widths[i]:Math.Max(1,(bounds.Width-gap*(labels.Count-1))/labels.Count);
                if(i==labels.Count-1)width=Math.Max(1,bounds.Right-x);
                TextRenderer.DrawText(g,labels[i],Font,new Rectangle(x,bounds.Top,width,bounds.Height),colors[i],flags|TextFormatFlags.EndEllipsis);
                x+=width+gap;
            }
        }
        private void EnsureDetailHeight() {
            if(!Expanded || IsDisposed)return;
            var owner=FindForm();if(owner==null)return;
            int statisticsHeight=TextRenderer.MeasureText(StatisticsText,Font,new Size(Math.Max(1,Width-16),Int32.MaxValue),TextFormatFlags.WordBreak|TextFormatFlags.NoPadding).Height;
            int timeHeight=Math.Max(18,Font.Height+2);
            int minimumHeight=statisticsHeight+timeHeight+12+Math.Max(20,Font.Height+4)+5+(SecondaryMetric==null?0:timeHeight)+(String.IsNullOrEmpty(SummaryText)?0:timeHeight)+120;
            var minimum=new Size(560,minimumHeight+Math.Max(0,owner.Height-owner.ClientSize.Height));
            if(owner.MinimumSize!=minimum)owner.MinimumSize=minimum;
        }
        protected override void OnFontChanged(EventArgs e) {base.OnFontChanged(e);EnsureDetailHeight();}
        protected override void OnResize(EventArgs e) {base.OnResize(e);EnsureDetailHeight();}
        public string StatisticsText { get {
            string primary=window == null ? "Waiting for samples" : "Min " + Format(window.Minimum) +
                "    Average " + Format(window.Mean) + "    Peak " + Format(window.Maximum) +
                Environment.NewLine + "Measurements " + window.MeasurementCount + "    Valid observations " +
                (window.ObservedValidFraction * 100).ToString("0") + "%";
            if(SecondaryMetric!=null)primary+=Environment.NewLine+SecondaryCaption+": "+(secondaryWindow==null?"Waiting for samples":
                "Min "+SecondaryFormat(secondaryWindow.Minimum)+"    Average "+SecondaryFormat(secondaryWindow.Mean)+"    Peak "+SecondaryFormat(secondaryWindow.Maximum)+
                "    Measurements "+secondaryWindow.MeasurementCount);
            if(TertiaryMetric!=null)primary+=Environment.NewLine+TertiaryCaption+": "+(tertiaryWindow==null?"Waiting for samples":
                "Min "+TertiaryFormat(tertiaryWindow.Minimum)+"    Average "+TertiaryFormat(tertiaryWindow.Mean)+"    Peak "+TertiaryFormat(tertiaryWindow.Maximum)+"    Measurements "+tertiaryWindow.MeasurementCount);
            return primary;
        } }
        public string CurrentText { get {
            if(retrySeconds>=0 && (window==null || window.LastObserved==null || window.LastObserved.Quality!=ReadingQuality.Stopped))
                return retrySeconds==0?"Reconnecting":"Reconnecting in "+retrySeconds+"s";
            if (window == null || window.LastObserved == null) return "Waiting for samples";
            return ReadingText(window.LastObserved,Divisor,Unit);
        } }
        private string ReadingText(MetricReading reading,double divisor,string unit) {
            return ReadingText(window,reading,divisor,unit);
        }
        private string SecondaryFormat(double? value) {return value.HasValue?(value.Value/secondaryDivisor).ToString("0.##",CultureInfo.CurrentCulture)+" "+SecondaryUnit:"Unavailable";}
        private string TertiaryFormat(double? value) {return value.HasValue?value.Value.ToString("0.##",CultureInfo.CurrentCulture)+" "+TertiaryUnit:"Unavailable";}
        private string ReadingText(MetricWindow context,MetricReading reading,double divisor,string unit) {
            if(context==null || context.LastSample==null)return "Waiting for samples";
            if(context.TrailingGap)return "Stale";
            if(reading==null)return "Unavailable";
            if(reading.Value.HasValue && context.EndSeconds-reading.SourceSeconds>6)return "Stale";
            if(reading.Quality!=ReadingQuality.Valid)return reading.Quality.ToString();
            return (reading.Value.Value/divisor).ToString("0.##",CultureInfo.CurrentCulture)+" "+unit;
        }
        public PerformanceGraph(string timeline, string metric, string caption, string unit, double divisor, double fixedMaximum, bool expanded) {
            if (String.IsNullOrWhiteSpace(timeline) || String.IsNullOrWhiteSpace(metric) ||
                !PerformanceHistory.Finite(divisor) || divisor <= 0 || !PerformanceHistory.Finite(fixedMaximum) || fixedMaximum < 0)
                throw new ArgumentException("Invalid graph definition");
            Timeline = timeline; Metric = metric; Caption = caption; Unit = unit;
            Divisor = divisor; FixedMaximum = fixedMaximum; Expanded = expanded;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.FromArgb(20, 27, 38); ForeColor = Color.FromArgb(88, 192, 166);
            Size = expanded ? new Size(850, 400) : new Size(150, 76);
            Cursor = expanded ? Cursors.Default : Cursors.Hand;
            AccessibleName = caption + " performance history"; AccessibleRole = AccessibleRole.Chart;
            TabStop = !expanded;
        }
        private string Format(double? value) {
            return value.HasValue ? (value.Value / Divisor).ToString("0.##", CultureInfo.CurrentCulture) + " " + Unit : "Unavailable";
        }
        public void Rebind(string metric, string caption) {
            if (String.IsNullOrWhiteSpace(metric)) throw new ArgumentException("Metric required");
            if (Metric == metric && Caption == caption) return;
            if(detail!=null || detailCleanup!=null)ReleaseDetail();
            Metric = metric; Caption = caption; window = null;bindingRevision++;primaryRevision=0;
            RelatedReadingsText = "";
            AccessibleName = caption + " performance history"; Invalidate();
        }
        // Observers run synchronously on the existing control owner. They never
        // retain history/controls/errors or add a poll, worker or paint request.
        public static Action<IDictionary> ConsumerObserver { get; set; }
        public static Func<string> ConsumerParent { get; set; }
        private long consumerSequence, bindingRevision, primaryRevision, secondaryRevision, tertiaryRevision, projectionRevision, projectionBinding, invalidationRevision, paintSequence;
        private IDictionary lastConsumerRefresh, lastConsumerPaint;
        private IDictionary primaryCapacityContext,tertiaryCapacityContext;
        private int primaryCapacityState,tertiaryCapacityState;
        private readonly ConsumerGate refreshGate=new ConsumerGate(), paintGate=new ConsumerGate();
        private sealed class ConsumerGate { public bool Seen, Failed; public long Signature, Notice, Suppressed; }
        private sealed class ConsumerRun {
            public long Revision, Start=Stopwatch.GetTimestamp(), Clock; public DateTime Utc=DateTime.UtcNow;
            public string Parent, DetailAction, Stage="projection", Outcome="failed", Error="none";
            public int QueriesAttempted, QueriesReturned, WindowsAssigned;
            public bool DetailSlowAllowed, ProjectionReturned, LayoutAttempted, LayoutReturned, InvalidationAttempted, InvalidationReturned;
            public double QueryMs, ProjectionMs, LayoutMs, InvalidationMs;
            public ConsumerRun(){Clock=Start;}
            public void Move(string next) {
                long now=Stopwatch.GetTimestamp();double ms=(now-Clock)*1000.0/Stopwatch.Frequency;
                switch(Stage){case "query":QueryMs+=ms;break;case "projection":ProjectionMs+=ms;break;case "layout":LayoutMs+=ms;break;case "invalidation":InvalidationMs+=ms;break;}
                Stage=next;Clock=now;
            }
        }
        private ConsumerRun BeginConsumer() {
            // Consume before callbacks so nested refreshes cannot borrow this ID.
            string action=pendingDetailAction;pendingDetailAction=null;
            try{var run=new ConsumerRun();run.DetailAction=action;run.DetailSlowAllowed=action!=null && pendingDetailSlowAllowed;run.Revision=++consumerSequence;var parent=ConsumerParent;if(parent!=null){try{run.Parent=parent();}catch{}}return run;}catch{return null;}
        }
        private MetricWindow QueryConsumerWindow(ConsumerRun run,PerformanceHistory source,string metric,double now,int budget) {
            if(run!=null){run.Move("query");run.QueriesAttempted++;}
            var result=source.Query(Timeline,metric,now,WindowMinutes*60,budget,6);
            if(run!=null){run.QueriesReturned++;run.Move("projection");}return result;
        }
        private void ConsumerWindowAssigned(ConsumerRun run,int slot) {
            if(run==null)return;run.WindowsAssigned++;
            if(slot==0)primaryRevision=run.Revision;else if(slot==1)secondaryRevision=run.Revision;else tertiaryRevision=run.Revision;
        }
        // Quality describes this cached display context only. It does not infer
        // collector health from a successful Query or turn missing data into zero.
        private static int ConsumerQuality(MetricWindow value) {
            if(value==null || value.LastSample==null)return 0;
            if(value.TrailingGap)return 3;var reading=value.LastObserved;if(reading==null)return 2;
            if(reading.Value.HasValue && value.EndSeconds-reading.SourceSeconds>6)return 3;
            switch(reading.Quality){case ReadingQuality.Valid:return 1;case ReadingQuality.Unavailable:return 2;case ReadingQuality.Stale:return 3;case ReadingQuality.Baseline:return 4;case ReadingQuality.Stopped:return 5;case ReadingQuality.Ambiguous:return 6;default:return 2;}
        }
        private static string ConsumerQualityName(int quality){switch(quality){case 0:return "waiting";case 1:return "valid";case 3:return "stale";case 4:return "baseline";case 5:return "stopped";case 6:return "ambiguous";default:return "unavailable";}}
        // These ages belong to the retained query clock, not the later Paint
        // callback or a device's physical measurement time. Copy scalars only;
        // no diagnostic frame retains a window/sample/reading or private label.
        // Optional reflection keeps this graph compatible with a history class
        // already loaded by an older launcher. Cache the method lookup once;
        // capture while constructing bounded frames, never on quiet paints.
        private static readonly System.Reflection.MethodInfo captureHardwareSource=typeof(PerformanceSample).GetMethod("CaptureHardwareSource",new[]{typeof(string)});
        private static readonly System.Reflection.MethodInfo captureSelectedSource=typeof(MetricWindow).GetMethod("CaptureLatestValidSource",Type.EmptyTypes);
        private static IDictionary ConsumerSeriesContext(MetricWindow value,bool configured) {
            var reading=value==null?null:value.LastObserved;var sample=value==null?null:value.LastSample;
            var context=new Hashtable{{"status",configured?(sample==null?"waiting":"available"):"not_configured"},
                {"quality",configured?ConsumerQualityName(ConsumerQuality(value)):"not_configured"},
                {"readingQuality",!configured||reading==null?null:reading.Quality.ToString().ToLowerInvariant()},
                {"querySeconds",!configured||value==null?null:(object)value.EndSeconds},
                {"observationSeconds",!configured||sample==null?null:(object)sample.Seconds},
                {"sourceSeconds",!configured||reading==null?null:(object)reading.SourceSeconds},
                {"observationAgeSeconds",!configured||value==null?null:(object)value.LastObservationAgeSeconds},
                {"lastNumericSourceAgeSeconds",!configured||value==null?null:(object)value.LastMeasurementAgeSeconds},
                {"latestValidSourceAgeSeconds",!configured||value==null?null:(object)value.LatestValidMeasurementAgeSeconds}};
            context["hardwareSourceStatus"]=!configured||sample==null||reading==null?"not_assessed":"missing";
            if(configured&&sample!=null&&reading!=null&&captureHardwareSource!=null){
                try{var source=captureHardwareSource.Invoke(sample,new object[]{reading.Name}) as IDictionary;
                    // Native capture returns only immutable-source scalar copies;
                    // flatten them so retained/public frame copies never alias a
                    // nested mutable receipt. The recorder validates again.
                    if(source!=null)foreach(DictionaryEntry pair in source)context[pair.Key]=pair.Value;
                }catch{context["hardwareSourceStatus"]="invalid";}
            }
            return context;
        }
        // Observe the completed numeric scale assignment at its existing UI
        // owner. Keep scalar context, never the extra queried window. The latest
        // observation can differ from the earlier valid capacity selected for
        // scale; its helper IDs must not be described as that selected source.
        private void ObserveCapacity(ConsumerRun run,bool primary,bool configured,bool sourcePresent,MetricWindow capacity,MetricWindow usage,double fixedMaximum,bool fresh) {
            try{
                var context=ConsumerSeriesContext(capacity,configured);
                bool hasValid=capacity!=null&&capacity.LatestValidValue.HasValue,positive=hasValid&&capacity.LatestValidValue.Value>0;
                string query=!configured?"not_configured":!sourcePresent?"no_source":"returned";
                bool visible=primary||TertiaryMetric!=null;
                string choice=!visible?"not_configured":primary&&SharedRateScale?"shared_rate_scale":configured&&sourcePresent&&positive?(fresh?"capacity_fresh":"capacity_last_known"):
                    (!configured||!sourcePresent)&&fixedMaximum>0?"fixed_scale":usage!=null&&usage.Maximum.HasValue?"observed_usage":"default_scale";
                context["capacityRole"]=primary?"primary":"tertiary";context["capacityQuery"]=query;context["capacityChoice"]=choice;
                context["calculationRevision"]=run==null?0L:run.Revision;context["calculationBindingRevision"]=bindingRevision;
                context["capacityHasValidValue"]=hasValid;context["capacityHasPositiveValue"]=positive;context["capacityFreshAtQuery"]=capacity==null?null:(object)fresh;
                context["selectedCapacitySourceAgeSeconds"]=hasValid?(object)capacity.LatestValidMeasurementAgeSeconds:null;
                context["selectedCapacitySourceSeconds"]=hasValid&&capacity.LatestValidMeasurementAgeSeconds.HasValue?(object)(capacity.EndSeconds-capacity.LatestValidMeasurementAgeSeconds.Value):null;
                context["selectedCapacityProvenance"]="not_assessed";
                // The v1 marker stays unknown for older loaded recorders. New
                // readers validate the optional selectedSource scalars before
                // promoting its canonical provenance/cache identity. Capture
                // from the query's actual selection, never its latest sample.
                context["selectedSourceContextStatus"]=!hasValid?"not_selected":"missing";
                if(hasValid&&captureSelectedSource!=null){
                    try{var selected=captureSelectedSource.Invoke(capacity,null) as IDictionary;
                        if(selected!=null){foreach(DictionaryEntry pair in selected){string key=pair.Key as string;if(key!=null)context["selectedSource"+Char.ToUpperInvariant(key[0])+key.Substring(1)]=pair.Value;}context["selectedSourceContextStatus"]="available";}
                    }catch{context["selectedSourceContextStatus"]="invalid";}
                }
                int state=(choice=="capacity_fresh"?1:choice=="capacity_last_known"?2:choice=="fixed_scale"?3:choice=="observed_usage"?4:choice=="default_scale"?5:choice=="shared_rate_scale"?6:0)+8*(query=="returned"?1:query=="no_source"?2:3);
                if(primary){primaryCapacityContext=context;primaryCapacityState=state;}else{tertiaryCapacityContext=context;tertiaryCapacityState=state;}
            }catch{} // Scalar evidence cannot interrupt the original projection.
        }
        private static IDictionary CopyCapacity(IDictionary context){return context==null?null:new Hashtable(context);}
        private static readonly string[] consumerSeriesKeys={"primarySeries","secondarySeries","tertiarySeries","entryPrimarySeries","entrySecondarySeries","entryTertiarySeries","drawingPrimarySeries","drawingSecondarySeries","drawingTertiarySeries","primaryCapacity","tertiaryCapacity","entryPrimaryCapacity","entryTertiaryCapacity","drawingPrimaryCapacity","drawingTertiaryCapacity"};
        private static IDictionary CopyConsumerFrame(IDictionary source) {
            if(source==null)return null;var copy=new Hashtable(source);
            // The new nested scalar contexts must not alias the retained frame,
            // a borrowed observer frame or a subsequent public snapshot.
            foreach(string key in consumerSeriesKeys){var context=source[key] as IDictionary;if(context!=null)copy[key]=new Hashtable(context);}
            return copy;
        }
        private static long ConsumerErrorSignature(string error){switch(error){case "none":return 0;case "cancelled":return 1;case "disposed":return 2;case "access_denied":return 3;case "io":return 4;case "invalid_operation":return 5;default:return 6;}}
        // Fixed choice/query states admit useful capacity changes even when all
        // plotted qualities stay the same. IDs, ages and revisions stay quiet.
        private long ConsumerQualitySignature {get{return ConsumerQuality(window)+8L*(SecondaryMetric==null?7:ConsumerQuality(secondaryWindow))+64L*(TertiaryMetric==null?7:ConsumerQuality(tertiaryWindow))+4294967296L*(primaryCapacityState+32L*tertiaryCapacityState);}}
        private static string ConsumerTransition(ConsumerGate gate,long signature,bool failed,double elapsed,long now,bool detailSlowAllowed=false) {
            string result=null;
            if(!gate.Seen)result="initial";else if(gate.Failed && !failed)result="recovered";else if(gate.Signature!=signature)result="changed";
            else if(detailSlowAllowed && !failed && elapsed>=100)result="slow";
            else if(now-gate.Notice>=30L*Stopwatch.Frequency){if(elapsed>=100)result="slow";else if(failed)result="summary";}
            if(result==null){gate.Suppressed++;return null;}
            gate.Seen=true;gate.Signature=signature;gate.Failed=failed;gate.Notice=now;return result;
        }
        private Hashtable ConsumerFrame(string operation,string outcome,string phase,string error,long sequence,DateTime started,long ticks,double elapsed,string parent) {
            long parentNumber;if(!Int64.TryParse(parent,out parentNumber)||parentNumber<=0)parent=null;
            return new Hashtable {{"ownerId",retentionOwner},{"operationId",Guid.NewGuid().ToString("N")},{"operation",operation},{"outcome",outcome},{"phase",phase},{"errorType",error},
                {"sequence",sequence},{"parentId",parent},{"startedAtUtc",started},{"endedAtUtc",DateTime.UtcNow},{"startedAtTicks",ticks},{"endedAtTicks",Stopwatch.GetTimestamp()},{"executionMs",elapsed},
                {"callingManagedThreadId",System.Threading.Thread.CurrentThread.ManagedThreadId},{"surface",Timeline=="overall"?"overall_graph":Timeline.StartsWith("profile:",StringComparison.Ordinal)?"profile_graph":"other_graph"},
                {"primaryQuality",ConsumerQualityName(ConsumerQuality(window))},{"secondaryQuality",SecondaryMetric==null?"not_configured":ConsumerQualityName(ConsumerQuality(secondaryWindow))},{"tertiaryQuality",TertiaryMetric==null?"not_configured":ConsumerQualityName(ConsumerQuality(tertiaryWindow))},
                {"primaryObservationAgeSeconds",window==null?null:(object)window.LastObservationAgeSeconds},{"primaryMeasurementAgeSeconds",window==null?null:(object)window.LatestValidMeasurementAgeSeconds},
                {"bindingRevision",bindingRevision},{"primaryRevision",primaryRevision},{"secondaryRevision",secondaryRevision},{"tertiaryRevision",tertiaryRevision},{"projectionRevision",projectionRevision},{"projectionMatchesBinding",projectionBinding==bindingRevision && projectionRevision>0},{"invalidationRevision",invalidationRevision},
                {"primarySeries",ConsumerSeriesContext(window,true)},{"secondarySeries",ConsumerSeriesContext(secondaryWindow,SecondaryMetric!=null)},{"tertiarySeries",ConsumerSeriesContext(tertiaryWindow,TertiaryMetric!=null)},
                {"primaryCapacity",CopyCapacity(primaryCapacityContext)},{"tertiaryCapacity",CopyCapacity(tertiaryCapacityContext)}};
        }
        private static void PublishConsumer(IDictionary frame,ConsumerGate gate,string transition) {
            if(transition==null)return;
            frame["transition"]=transition;frame["suppressedOperations"]=gate.Suppressed;gate.Suppressed=0;
            var observer=ConsumerObserver;if(observer!=null){try{observer(frame);}catch{}} // Evidence must not replace the original return/error.
        }
        private void FinishConsumer(ConsumerRun run) {
            if(run==null)return;
            try{
                string phase=run.Stage;run.Move("finished");double elapsed=(run.Clock-run.Start)*1000.0/Stopwatch.Frequency;
                var frame=ConsumerFrame("refresh",run.Outcome,phase,run.Error,run.Revision,run.Utc,run.Start,elapsed,run.Parent);
                if(run.DetailAction!=null)frame["detailActionId"]=run.DetailAction;
                frame["queriesAttempted"]=run.QueriesAttempted;frame["queriesReturned"]=run.QueriesReturned;frame["windowsAssigned"]=run.WindowsAssigned;
                frame["projectionReturned"]=run.ProjectionReturned;frame["layoutReturned"]=run.LayoutReturned;frame["invalidationAttempted"]=run.InvalidationAttempted;frame["invalidationReturned"]=run.InvalidationReturned;
                frame["queryMs"]=run.QueriesAttempted==0?null:(object)run.QueryMs;frame["projectionMs"]=run.ProjectionMs;frame["layoutMs"]=run.LayoutAttempted?(object)run.LayoutMs:null;frame["invalidationMs"]=run.InvalidationAttempted?(object)run.InvalidationMs:null;
                // A later query/layout/invalidated callback can fail after some
                // fields changed. Slot revisions deliberately preserve that fact.
                lastConsumerRefresh=CopyConsumerFrame(frame);
                long signature=ConsumerQualitySignature+512L*run.WindowsAssigned+2048L*run.QueriesReturned+16384L*(run.Outcome=="returned"?1:run.Outcome=="skipped_disposed"?2:0)+65536L*(run.ProjectionReturned?1:0)+131072L*(run.LayoutReturned?1:0)+262144L*(run.InvalidationReturned?1:0)+524288L*(phase=="query"?1:phase=="projection"?2:phase=="layout"?3:phase=="invalidation"?4:0)+4194304L*ConsumerErrorSignature(run.Error);
                string transition=ConsumerTransition(refreshGate,signature,run.Outcome=="failed",elapsed,run.Clock,run.DetailSlowAllowed);
                PublishConsumer(frame,refreshGate,transition);
            }catch{} // Private optional bookkeeping cannot change UI behavior.
        }
        public IDictionary GetDiagnosticConsumer() {
            if(System.Threading.Thread.CurrentThread.ManagedThreadId!=retentionThread)return new Hashtable{{"status","wrong_thread"}};
            return new Hashtable{{"status",IsDisposed?"disposed":"available"},{"refreshAttempts",consumerSequence},{"paintCallbacks",paintSequence},
                {"lastRefresh",CopyConsumerFrame(lastConsumerRefresh)},{"lastPaint",CopyConsumerFrame(lastConsumerPaint)}};
        }
        protected override void OnPaint(PaintEventArgs e) {
            long started=Stopwatch.GetTimestamp(),sequence=++paintSequence,primary=primaryRevision,secondary=secondaryRevision,tertiary=tertiaryRevision,projection=projectionRevision,binding=bindingRevision;
            // Borrow entry and post-handler windows only for this synchronous
            // callback. Existing Paint handlers may refresh/rebind before drawing;
            // observing them must not freeze or change the windows drawing uses.
            MetricWindow entryPrimary=window,entrySecondary=secondaryWindow,entryTertiary=tertiaryWindow,drawingPrimary=null,drawingSecondary=null,drawingTertiary=null;
            IDictionary entryPrimaryCapacity=primaryCapacityContext,entryTertiaryCapacity=tertiaryCapacityContext,drawingPrimaryCapacity=null,drawingTertiaryCapacity=null;
            bool entrySecond=SecondaryMetric!=null,entryThird=TertiaryMetric!=null,drawingSecond=false,drawingThird=false;
            DateTime utc=DateTime.UtcNow;string outcome="failed",error="none";long drawingStarted=0;
            try{PaintHistory(e,ref drawingStarted,ref drawingPrimary,ref drawingSecondary,ref drawingTertiary,ref drawingSecond,ref drawingThird,ref drawingPrimaryCapacity,ref drawingTertiaryCapacity);outcome=Width<24 || Height<32?"skipped_size":"returned";}
            catch(Exception failure){error=DetailError(failure);throw;}
            finally{
                try{
                    long ended=Stopwatch.GetTimestamp();double elapsed=(ended-started)*1000.0/Stopwatch.Frequency;
                    bool changed=primary!=primaryRevision || secondary!=secondaryRevision || tertiary!=tertiaryRevision || projection!=projectionRevision || binding!=bindingRevision;
                    long signature=ConsumerQualitySignature+512L*(outcome=="returned"?1:outcome=="skipped_size"?2:0)+2048L*(changed?1:0)+4096L*(projectionBinding==bindingRevision && projectionRevision>0?1:0)+8192L*ConsumerErrorSignature(error)+65536L*(drawingStarted==0?1:0);
                    string transition=ConsumerTransition(paintGate,signature,outcome=="failed",elapsed,ended);
                    // No frame/GUID is allocated for an unchanged healthy paint.
                    // The cached last frame is the last admitted observation,
                    // not an assertion that each intervening callback was drawn.
                    if(transition!=null){
                        string parent=null;var getParent=ConsumerParent;if(getParent!=null){try{parent=getParent();}catch{}}
                        var frame=ConsumerFrame("paint",outcome,outcome=="failed"?(drawingStarted==0?"paint_handlers":"drawing"):"paint_callback",error,sequence,utc,started,elapsed,parent);
                        frame["paintHandlersMs"]=(drawingStarted==0?ended-started:drawingStarted-started)*1000.0/Stopwatch.Frequency;
                        frame["drawingMs"]=drawingStarted==0 || outcome=="skipped_size"?null:(object)((ended-drawingStarted)*1000.0/Stopwatch.Frequency);
                        frame["entryPrimaryRevision"]=primary;frame["entrySecondaryRevision"]=secondary;frame["entryTertiaryRevision"]=tertiary;frame["entryProjectionRevision"]=projection;frame["entryBindingRevision"]=binding;frame["cacheChangedDuringPaint"]=changed;
                        frame["entryPrimarySeries"]=ConsumerSeriesContext(entryPrimary,true);frame["entrySecondarySeries"]=ConsumerSeriesContext(entrySecondary,entrySecond);frame["entryTertiarySeries"]=ConsumerSeriesContext(entryTertiary,entryThird);
                        frame["drawingPrimarySeries"]=drawingStarted==0?null:ConsumerSeriesContext(drawingPrimary,true);frame["drawingSecondarySeries"]=drawingStarted==0?null:ConsumerSeriesContext(drawingSecondary,drawingSecond);frame["drawingTertiarySeries"]=drawingStarted==0?null:ConsumerSeriesContext(drawingTertiary,drawingThird);
                        frame["entryPrimaryCapacity"]=CopyCapacity(entryPrimaryCapacity);frame["entryTertiaryCapacity"]=CopyCapacity(entryTertiaryCapacity);
                        frame["drawingPrimaryCapacity"]=CopyCapacity(drawingPrimaryCapacity);frame["drawingTertiaryCapacity"]=CopyCapacity(drawingTertiaryCapacity);
                        lastConsumerPaint=CopyConsumerFrame(frame);PublishConsumer(frame,paintGate,transition);
                    }
                }catch{} // Paint exceptions keep their original identity.
            }
        }
        public void RefreshHistory(PerformanceHistory source, double now) {
            var report = HistoryTiming.Report;
            if (report == null) { RefreshHistoryCore(source, now); return; }
            long started = System.Diagnostics.Stopwatch.GetTimestamp();
            bool failed = true;
            try {
                RefreshHistoryCore(source, now);
                failed = false;
            } finally { report("Sampler.PerformanceGraph", started, failed); }
        }
        private void RefreshHistoryCore(PerformanceHistory source, double now) {
            var run=BeginConsumer();
            try{
                if(IsDisposed){if(run!=null){run.Outcome="skipped_disposed";run.Stage="disposed";}return;}
                RefreshHistoryCore(source,now,run);if(run!=null)run.Outcome="returned";
            }catch(Exception failure){if(run!=null)run.Error=DetailError(failure);throw;}
            finally{FinishConsumer(run);}
        }
        private void RefreshHistoryCore(PerformanceHistory source,double now,ConsumerRun run) {
            if (IsDisposed) return;
            history = source;
            window = source == null ? null : QueryConsumerWindow(run,source,Metric,now,Math.Max(1, Math.Min(2048, ClientSize.Width - 16)));
            ConsumerWindowAssigned(run,0);
            secondaryWindow=source==null || SecondaryMetric==null ? null : QueryConsumerWindow(run,source,SecondaryMetric,now,Math.Max(1,Math.Min(2048,ClientSize.Width-16)));
            ConsumerWindowAssigned(run,1);
            tertiaryWindow=source==null || TertiaryMetric==null ? null : QueryConsumerWindow(run,source,TertiaryMetric,now,Math.Max(1,Math.Min(2048,ClientSize.Width-16)));
            ConsumerWindowAssigned(run,2);
            MetricWindow observedTertiaryCapacity=null;bool observedTertiaryFresh=false;
            double tertiaryMaximum=tertiaryFixedMaximum;
            TertiaryAxisDescription=tertiaryMaximum>0?"Fixed scale":"Scale follows observed values";
            if(source!=null && TertiaryCapacityMetric!=null){
                var capacityWindow=QueryConsumerWindow(run,source,TertiaryCapacityMetric,now,1);
                observedTertiaryCapacity=capacityWindow;
                var capacity=capacityWindow.LatestValidValue;
                tertiaryMaximum=capacity.HasValue && capacity.Value>0?capacity.Value:0;
                bool fresh=!capacityWindow.TrailingGap && capacityWindow.LastObserved!=null && capacityWindow.LastObserved.Quality==ReadingQuality.Valid && capacityWindow.LastMeasurementAgeSeconds<=6;
                observedTertiaryFresh=fresh;
                TertiaryAxisDescription=tertiaryMaximum>0?"Capacity scale: "+TertiaryFormat(tertiaryMaximum)+(fresh?"":" (last known)"):"Scale follows observed usage; capacity unavailable";
            }
            if(tertiaryMaximum==0)tertiaryMaximum=tertiaryWindow!=null && tertiaryWindow.Maximum.HasValue?tertiaryWindow.Maximum.Value*1.1:1;
            TertiaryMaximum=Math.Max(tertiaryMaximum,0.000001);
            ObserveCapacity(run,false,TertiaryCapacityMetric!=null,source!=null,observedTertiaryCapacity,tertiaryWindow,tertiaryFixedMaximum,observedTertiaryFresh);
            SummaryText=Timeline=="overall" && Metric=="ram.percent" ? MemorySummary("ram",now) :
                Timeline=="overall" && Metric=="vram.used.gib" ? MemorySummary("vram",now) : "";
            MetricWindow observedPrimaryCapacity=null;bool observedPrimaryFresh=false;
            double maximum=FixedMaximum;
            AxisDescription=maximum>0 ? "Fixed scale" : "Scale follows observed values";
            if(Timeline=="overall" && Metric=="vram.used.gib") {
                var capacityWindow=source==null ? null : QueryConsumerWindow(run,source,"vram.total.gib",now,1);
                observedPrimaryCapacity=capacityWindow;
                var capacity=capacityWindow==null ? null : capacityWindow.LatestValidValue;
                maximum=capacity.HasValue && capacity.Value>0 ? capacity.Value : 0;
                bool fresh=capacityWindow!=null && !capacityWindow.TrailingGap && capacityWindow.LastObserved!=null &&
                    capacityWindow.LastObserved.Quality==ReadingQuality.Valid && capacityWindow.LastMeasurementAgeSeconds<=6;
                observedPrimaryFresh=fresh;
                AxisDescription=maximum>0 ? "Capacity scale: "+Format(maximum)+(fresh?"":" (last known)") : "Scale follows observed usage; capacity unavailable";
            }
            if(maximum==0)maximum=window!=null && window.Maximum.HasValue ? window.Maximum.Value*1.1 : 1;
            PlotMaximum=Math.Max(maximum,0.000001);
            SecondaryMaximum=secondaryFixedMaximum;
            if(SharedRateScale){
                double peak=Math.Max(window!=null && window.Maximum.HasValue?window.Maximum.Value:0,secondaryWindow!=null && secondaryWindow.Maximum.HasValue?secondaryWindow.Maximum.Value:0);
                PlotMaximum=SecondaryMaximum=Math.Max(peak*1.1,1);
                AxisDescription="Shared rate scale: "+Format(PlotMaximum);
            }
            ObserveCapacity(run,true,Timeline=="overall"&&Metric=="vram.used.gib",source!=null,observedPrimaryCapacity,window,FixedMaximum,observedPrimaryFresh);
            RelatedReadingsText="";
            if(Timeline=="overall" && Metric.StartsWith("disk.",StringComparison.Ordinal) && Metric.EndsWith(".busy.percent",StringComparison.Ordinal)) {
                string prefix=Metric.Substring(0,Metric.Length-".busy.percent".Length);
                var sample=window==null ? null : window.LastSample;
                RelatedReadingsText="Read: "+ReadingText(sample==null ? null : sample.Find(prefix+".read.bytes_per_second"),1024,"KiB/s")+
                    "; write: "+ReadingText(sample==null ? null : sample.Find(prefix+".write.bytes_per_second"),1024,"KiB/s");
            }
            retrySeconds=IsProfileDisk && ProfileDiskRetrySeconds!=null ? ProfileDiskRetrySeconds() : -1;
            AccessibleDescription = Caption + ": " + CurrentText + ". " + WindowMinutes + "-minute history.";
            AccessibleDescription+=" "+AxisDescription+".";
            if(SecondaryMetric!=null)AccessibleDescription+=" "+SecondaryCaption+": "+SecondaryCurrentText+". "+(SharedRateScale?"Shared rate scale: ":"Separate scales: ")+Format(PlotMaximum)+"; "+SecondaryFormat(SecondaryMaximum)+".";
            if(TertiaryMetric!=null)AccessibleDescription+=" "+TertiaryCaption+": "+TertiaryCurrentText+". "+TertiaryAxisDescription+".";
            if(Timeline=="overall" && (Metric.IndexOf("temperature",StringComparison.Ordinal)>=0 || (SecondaryMetric!=null && SecondaryMetric.IndexOf("temperature",StringComparison.Ordinal)>=0)))
                AccessibleDescription+=" Temperatures are whole-PC sensor readings, not per-profile temperatures.";
            if(RelatedReadingsText.Length>0)AccessibleDescription+=" "+RelatedReadingsText+".";
            if(SummaryText.Length>0)AccessibleDescription+=" "+SummaryText;
            if(Timeline.StartsWith("profile:",StringComparison.Ordinal))AccessibleDescription+=" Owned profile processes only; sampled independently from whole-PC totals.";
            if(IsProfileDisk)
                AccessibleDescription+=" Lines show each measured disk interval at its actual time; gaps are unmeasured, not zero activity.";
            if(Expanded) AccessibleDescription += " " + StatisticsText;
            if(run!=null){run.ProjectionReturned=true;projectionRevision=run.Revision;projectionBinding=bindingRevision;run.LayoutAttempted=true;run.Move("layout");}
            EnsureDetailHeight();
            if(run!=null){run.LayoutReturned=true;run.InvalidationAttempted=true;run.Move("invalidation");}
            Invalidate();
            if(run!=null){run.InvalidationReturned=true;invalidationRevision=run.Revision;run.Move("returned");}
        }
        private void PaintHistory(PaintEventArgs e,ref long drawingStarted,ref MetricWindow drawingPrimary,ref MetricWindow drawingSecondary,ref MetricWindow drawingTertiary,ref bool drawingSecond,ref bool drawingThird,ref IDictionary drawingPrimaryCapacity,ref IDictionary drawingTertiaryCapacity) {
            base.OnPaint(e);
            drawingStarted=Stopwatch.GetTimestamp();
            drawingPrimary=window;drawingSecondary=secondaryWindow;drawingTertiary=tertiaryWindow;drawingSecond=SecondaryMetric!=null;drawingThird=TertiaryMetric!=null;
            drawingPrimaryCapacity=primaryCapacityContext;drawingTertiaryCapacity=tertiaryCapacityContext;
            if (Width < 24 || Height < 32) return;
            var g = e.Graphics;
            int titleHeight=Math.Max(20,Font.Height+4), timeHeight=Math.Max(18,Font.Height+2);
            string heading=Caption+"  "+CurrentText;
            if(!Expanded && !String.IsNullOrEmpty(SummaryText))heading=Caption+"  "+(Metric=="vram.used.gib"?"":CurrentText+"  ")+SummaryText;
            if(!Expanded)DrawCompactHeading(g,new Rectangle(7,3,Width-14,titleHeight));
            else TextRenderer.DrawText(g, heading, Font,
                new Rectangle(7, 3, Width - 14, titleHeight), SecondaryMetric==null?TextColor:ForeColor,
                TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
            int statisticsHeight = Expanded ? TextRenderer.MeasureText(StatisticsText, Font,
                new Size(Math.Max(1, Width-16), Int32.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPadding).Height : 0;
            int bottom = Expanded ? statisticsHeight + timeHeight + 12 : Math.Max(15,Font.Height+2);
            int plotTop=titleHeight+5;
            if(Expanded && SecondaryMetric!=null){
                int legendWidth=TertiaryMetric==null?Width-14:(Width-14)/2;
                TextRenderer.DrawText(g,LegendText(SecondaryCaption,SecondaryCurrentText,legendWidth),Font,new Rectangle(7,plotTop,legendWidth,timeHeight),SecondaryColor,TextFormatFlags.EndEllipsis|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding);
                if(TertiaryMetric!=null)TextRenderer.DrawText(g,LegendText(TertiaryCaption,TertiaryCurrentText,Width-14-legendWidth),Font,new Rectangle(7+legendWidth,plotTop,Width-14-legendWidth,timeHeight),TertiaryColor,TextFormatFlags.EndEllipsis|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding);
                plotTop+=timeHeight;
            }
            if(Expanded && !String.IsNullOrEmpty(SummaryText)) {
                TextRenderer.DrawText(g,SummaryText,Font,new Rectangle(7,plotTop,Width-14,timeHeight),TextColor,
                    TextFormatFlags.EndEllipsis|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding);
                plotTop+=timeHeight;
            }
            var plot = Expanded?new Rectangle(8, plotTop, Width - 16, Math.Max(1, Height - plotTop - bottom)):CompactPlotBounds;
            using (var grid = new Pen(GridColor)) {
                g.DrawRectangle(grid, plot);
                g.DrawLine(grid, plot.Left, plot.Top + plot.Height / 2, plot.Right, plot.Top + plot.Height / 2);
            }
            if(window!=null && IsProfileDisk){
                if(Expanded)TextRenderer.DrawText(g,Format(PlotMaximum),Font,
                    new Rectangle(plot.Right-120,plot.Top+3,115,timeHeight),MutedColor,TextFormatFlags.Right|TextFormatFlags.SingleLine);
                DrawProfileDiskIntervals(g,plot);
            }
            if (window != null && !IsProfileDisk) {
                var buckets = window.Buckets;
                double maximum = PlotMaximum;
                if (Expanded) TextRenderer.DrawText(g, Format(maximum), Font,
                    new Rectangle(plot.Right - 120, plot.Top + 3, 115, timeHeight), MutedColor,
                    TextFormatFlags.Right | TextFormatFlags.SingleLine);
                PointF? previous = null;
                using (var line = new Pen(ForeColor, Expanded ? 1.8f : 1.2f)) {
                    foreach (var bucket in buckets) {
                        // Empty display buckets are not missing measurements.
                        // The next observation carries genuine time/quality/source breaks.
                        if (!bucket.Last.HasValue) { if(bucket.Observations>0)previous=null; continue; }
                        float x = plot.Left + (float)(((bucket.StartSeconds + bucket.EndSeconds) / 2 - window.StartSeconds) /
                            (window.EndSeconds - window.StartSeconds) * plot.Width);
                        Func<double, float> y = value => plot.Bottom - (float)(Math.Max(0, Math.Min(1, value / maximum)) * plot.Height);
                        var current = new PointF(x, y(bucket.Last.Value));
                        // Preserve sampled spikes, but never join across missing/invalid/generation boundaries.
                        g.DrawLine(line, x, y(bucket.Minimum.Value), x, y(bucket.Maximum.Value));
                        if (previous.HasValue && !bucket.HasGap) g.DrawLine(line, previous.Value, current);
                        else g.DrawEllipse(line, x - 1, current.Y - 1, 2, 2);
                        // A break prevents the incoming line; a valid observation
                        // after it can still connect to the next valid bucket.
                        previous = current;
                    }
                }
            }
            if(secondaryWindow!=null){
                if(Expanded)TextRenderer.DrawText(g,SecondaryFormat(SecondaryMaximum),Font,new Rectangle(plot.Left+3,plot.Top+3,120,timeHeight),SecondaryColor,TextFormatFlags.SingleLine);
                PointF? previous=null;
                using(var line=new Pen(SecondaryColor,Expanded?1.8f:1.2f)){
                    foreach(var bucket in secondaryWindow.Buckets){
                        if(!bucket.Last.HasValue){if(bucket.Observations>0)previous=null;continue;}
                        float x=plot.Left+(float)(((bucket.StartSeconds+bucket.EndSeconds)/2-secondaryWindow.StartSeconds)/(secondaryWindow.EndSeconds-secondaryWindow.StartSeconds)*plot.Width);
                        Func<double,float> y=value=>plot.Bottom-(float)(Math.Max(0,Math.Min(1,value/SecondaryMaximum))*plot.Height);
                        var current=new PointF(x,y(bucket.Last.Value));
                        g.DrawLine(line,x,y(bucket.Minimum.Value),x,y(bucket.Maximum.Value));
                        if(previous.HasValue && !bucket.HasGap)g.DrawLine(line,previous.Value,current);else g.DrawEllipse(line,x-1,current.Y-1,2,2);
                        previous=current;
                    }
                }
            }
            if(tertiaryWindow!=null){
                if(Expanded)TextRenderer.DrawText(g,TertiaryFormat(TertiaryMaximum),Font,new Rectangle(plot.Left+3,plot.Top+timeHeight+3,160,timeHeight),TertiaryColor,TextFormatFlags.SingleLine);
                PointF? previous=null;
                using(var line=new Pen(TertiaryColor,Expanded?1.8f:1.2f)){
                    foreach(var bucket in tertiaryWindow.Buckets){
                        if(!bucket.Last.HasValue){if(bucket.Observations>0)previous=null;continue;}
                        float x=plot.Left+(float)(((bucket.StartSeconds+bucket.EndSeconds)/2-tertiaryWindow.StartSeconds)/(tertiaryWindow.EndSeconds-tertiaryWindow.StartSeconds)*plot.Width);
                        Func<double,float> y=value=>plot.Bottom-(float)(Math.Max(0,Math.Min(1,value/TertiaryMaximum))*plot.Height);
                        var current=new PointF(x,y(bucket.Last.Value));
                        g.DrawLine(line,x,y(bucket.Minimum.Value),x,y(bucket.Maximum.Value));
                        if(previous.HasValue && !bucket.HasGap)g.DrawLine(line,previous.Value,current);else g.DrawEllipse(line,x-1,current.Y-1,2,2);
                        previous=current;
                    }
                }
            }
            TextRenderer.DrawText(g, WindowMinutes + " min ago", Font,
                new Rectangle(plot.Left,plot.Bottom+1,Math.Max(1,plot.Width-55),timeHeight), MutedColor,
                TextFormatFlags.EndEllipsis|TextFormatFlags.SingleLine|TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, "now", Font, new Rectangle(plot.Right - 55, plot.Bottom + 1, 55, timeHeight),
                MutedColor, TextFormatFlags.Right | TextFormatFlags.SingleLine);
            if (Expanded) {
                TextRenderer.DrawText(g, StatisticsText, Font, new Rectangle(8, Height - statisticsHeight - 8, Width - 16, statisticsHeight), TextColor,
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);
            }
        }
        // Keep the measured value and its unit when narrow compact legends cannot
        // fit the caption too. Full series names remain in tooltip/accessibility.
        public string LegendText(string caption,string value,int width) {
            string full=caption+"  "+value;
            return !Expanded && TextRenderer.MeasureText(full,Font,Size.Empty,TextFormatFlags.SingleLine|TextFormatFlags.NoPadding).Width>width ? value : full;
        }
        // A native delegate is bound once by GUI. Standalone graph consumers do
        // not need Diagnostics; no PowerShell closure runs from this UI timer.
        public static Action<IDictionary> DetailObserver {get;set;}
        public static Func<string> DetailParent {get;set;}
        private Action detailCleanup;
        private string detailOwner;
        private string pendingDetailAction;
        private bool detailOpening,detailCleaning,detailActive,pendingDetailSlowAllowed;
        private readonly string retentionOwner=Guid.NewGuid().ToString("N");
        private readonly int retentionThread=System.Threading.Thread.CurrentThread.ManagedThreadId;
        private bool timerReleasePending;
        private long detailTimersAcquired,detailTimersDisposed,detailCleanupAttempts,detailCleanupFailures,detailCleanupReturned;
        // Called by the existing UI owner/observer, never by the recorder worker.
        // Do not query history, clone arrays, traverse controls or capture delegate
        // targets here. Wrong-thread observations carry no stale/zero owner facts.
        public IDictionary GetDiagnosticRetention(){
            int caller=System.Threading.Thread.CurrentThread.ManagedThreadId;
            if(caller!=retentionThread)return new Hashtable{{"status","wrong_thread"}};
            long started=Stopwatch.GetTimestamp();DateTime utc=DateTime.UtcNow;
            int windows=0,observations=0,buckets=0;
            foreach(var cached in new[]{window,secondaryWindow,tertiaryWindow})if(cached!=null){windows++;observations+=cached.RetainedObservations;buckets+=cached.RetainedBuckets;}
            return new Hashtable{{"status",IsDisposed?"disposed":"available"},{"ownerId",retentionOwner},
                {"windowReferences",windows},{"observationReferences",observations},{"bucketReferences",buckets},
                {"historyReferences",history==null?0:1},{"workspaceCallbacks",OpenInWorkspace==null?0:1},
                {"detailFormReferences",detail==null?0:1},{"detailFormDisposed",detail==null?(object)null:detail.IsDisposed},
                {"cleanupCallbacks",detailCleanup==null?0:1},{"timerReleasePending",timerReleasePending},
                {"timersAcquired",detailTimersAcquired},{"timerDisposeReturned",detailTimersDisposed},
                {"cleanupAttempts",detailCleanupAttempts},{"cleanupFailures",detailCleanupFailures},{"cleanupReturned",detailCleanupReturned},
                {"ownerManagedThreadId",retentionThread},{"callingManagedThreadId",caller},
                {"startedAtUtc",utc.ToString("o")},{"endedAtUtc",DateTime.UtcNow.ToString("o")},{"snapshotMs",DetailMs(Stopwatch.GetTimestamp()-started)}};
        }
        private Exception lastDetailFailure, lastDetailCleanupFailure, lastDetailEvidenceFailure, lastDetailReleaseSecondaryFailure;
        private Exception lastDetailRefreshFailure;
        private long detailRefreshFailures, detailRefreshRecoveries, lastDetailNotice;
        private static double DetailMs(long ticks){return ticks*1000.0/Stopwatch.Frequency;}
        private static string DetailError(Exception error){
            if(error==null)return "none";
            if(error is OperationCanceledException)return "cancelled";
            if(error is ObjectDisposedException)return "disposed";
            if(error is UnauthorizedAccessException)return "access_denied";
            if(error is System.IO.IOException)return "io";
            if(error is InvalidOperationException)return "invalid_operation";
            return "other";
        }
        private sealed class DetailRun {
            internal string Id=Guid.NewGuid().ToString("N"),Owner,Operation,Parent,Phase="preparation";
            internal DateTime Started=DateTime.UtcNow;
            internal long Ticks=Stopwatch.GetTimestamp(),At;
            internal Dictionary<string,double> Phases=new Dictionary<string,double>();
            internal DetailRun(string owner,string operation){Owner=owner;Operation=operation;At=Ticks;}
            internal void Stage(string phase){long now=Stopwatch.GetTimestamp();Phases[Phase]=DetailMs(now-At);Phase=phase;At=now;}
        }
        private DetailRun BeginDetail(string owner,string operation){
            var run=new DetailRun(owner,operation);
            try{var parent=DetailParent;if(parent!=null)run.Parent=parent();}catch(Exception error){lastDetailEvidenceFailure=error;}
            return run;
        }
        private void ObserveDetail(DetailRun run,string outcome,Exception original,Exception cleanup,bool? formDisposed,bool? timerReleased){
            var observer=DetailObserver;if(observer==null)return;
            string phase=run.Phase;if(outcome!="started")run.Stage("ended");
            // This is caller execution, including history query/control preparation.
            // A returned Workspace route is not selected/visible/painted proof.
            var data=new Hashtable{{"ownerId",run.Owner},{"actionId",run.Id},{"operation",run.Operation},{"outcome",outcome},{"phase",phase},
                {"parentId",run.Parent},{"startedAtUtc",run.Started},{"endedAtUtc",DateTime.UtcNow},{"executionMs",DetailMs(Stopwatch.GetTimestamp()-run.Ticks)},
                {"phases",run.Phases},{"originalError",DetailError(original)},{"cleanupError",DetailError(cleanup)},
                {"formDisposed",formDisposed},{"timerDisposeReturned",timerReleased},{"failedRefreshes",detailRefreshFailures},{"refreshRecoveries",detailRefreshRecoveries},
                {"callingManagedThreadId",System.Threading.Thread.CurrentThread.ManagedThreadId}};
            try{data["graphRetention"]=GetDiagnosticRetention();observer(data);}catch(Exception error){lastDetailEvidenceFailure=error;}
        }
        private void RefreshDetail(PerformanceGraph graph,string operation){
            var run=BeginDetail(detailOwner,operation);run.Stage("history_refresh");
            try{
                string previous=graph.pendingDetailAction;
                bool previousSlow=graph.pendingDetailSlowAllowed;
                graph.pendingDetailAction=run.Id;
                graph.pendingDetailSlowAllowed=operation=="timer_refresh" && lastDetailNotice==0;
                try{graph.RefreshHistory(history, PerformanceHistory.NowSeconds);}
                finally{graph.pendingDetailAction=previous;graph.pendingDetailSlowAllowed=previousSlow;}
                bool recovered=lastDetailRefreshFailure!=null;
                if(recovered){detailRefreshRecoveries++;lastDetailRefreshFailure=null;}
                long now=Stopwatch.GetTimestamp();
                // Healthy two-second polling stays quiet. Failed/slow repeats are
                // summarized no more often than every thirty monotonic seconds.
                bool slow=DetailMs(now-run.Ticks)>=100;
                if(operation=="initial_refresh" || recovered || (slow && (lastDetailNotice==0 || DetailMs(now-lastDetailNotice)>=30000))){
                    // Initial admission and recovery are separate from the
                    // timer's slow-repeat budget. Neither hides its first stall.
                    lastDetailNotice=operation=="timer_refresh" && slow ? now : 0;
                    ObserveDetail(run,recovered?"recovered":slow?"slow":"returned",null,null,null,null);
                }
            }catch(Exception error){
                detailRefreshFailures++;bool first=lastDetailRefreshFailure==null;
                lastDetailRefreshFailure=error;lastDetailFailure=error;long now=Stopwatch.GetTimestamp();
                if(first || lastDetailNotice==0 || DetailMs(now-lastDetailNotice)>=30000){lastDetailNotice=now;ObserveDetail(run,"failed",error,null,null,null);}
                throw; // Keep the original native callback exception contract.
            }
        }
        private void ReleaseDetail(){
            // Form disposal and Timer release have independent attempts. Keep the
            // closure/form owner until both are confirmed; a failed Dispose may
            // never raise Disposed again, so parent/rebind/open can retry it.
            // The second error belongs to this release attempt. Historical errors
            // remain private but must not be attached to an unrelated retry.
            lastDetailReleaseSecondaryFailure=null;
            detailActive=false;
            Exception original=null;
            var cleanup=detailCleanup;
            try{if(detail!=null && !detail.IsDisposed)detail.Dispose();}catch(Exception error){original=error;lastDetailCleanupFailure=error;}
            try{if(cleanup!=null && detailCleanup==cleanup)cleanup();}
            catch(Exception error){lastDetailCleanupFailure=error;if(original==null)throw;lastDetailReleaseSecondaryFailure=error;}
            if(original!=null)ExceptionDispatchInfo.Capture(original).Throw();
        }
        public Form OpenDetail() {
            // Workspace admission may synchronously pump another click, rebind
            // the compact graph, or close the form before returning.
            if(detailOpening || detailCleaning)return null;
            detailOpening=true;
            try{return OpenOwnedDetail();}finally{detailOpening=false;}
        }
        private Form OpenOwnedDetail() {
            var run=BeginDetail(HasDetail && detailActive?detailOwner:Guid.NewGuid().ToString("N"),"open");
            if(Expanded || IsDisposed){ObserveDetail(run,"refused",null,null,IsDisposed,null);return null;}
            if(HasDetail && detailActive){
                var existing=detail;
                run.Operation="reuse";ObserveDetail(run,"started",null,null,false,null);run.Stage("workspace_route");
                try{
                    if(existing==detail && detailActive){if(OpenInWorkspace!=null)OpenInWorkspace(existing);else existing.Activate();}
                    bool retained=existing==detail && !existing.IsDisposed && detailActive;
                    ObserveDetail(run,retained?"returned":"refused",null,null,existing.IsDisposed,null);
                    return retained?existing:null;
                }
                catch(Exception error){lastDetailFailure=error;ObserveDetail(run,"failed",error,null,existing.IsDisposed,null);throw;}
            }
            // An earlier failed release may leave a disposed Form with a retained
            // Timer. Do not overwrite that owner with another detail allocation.
            ObserveDetail(run,"started",null,null,null,null);
            if(detail!=null || detailCleanup!=null){
                run.Stage("cleanup");
                try{ReleaseDetail();}catch(Exception error){lastDetailFailure=error;ObserveDetail(run,"failed",error,lastDetailReleaseSecondaryFailure,detail==null?(bool?)null:detail.IsDisposed,false);throw;}
            }
            detailOwner=run.Owner;detailRefreshFailures=detailRefreshRecoveries=0;lastDetailRefreshFailure=null;lastDetailNotice=0;
            Form form=null;Timer timer=null;bool timerReleased=false;Action cleanup=null;
            cleanup=delegate {
                if(detailCleaning || detailCleanup!=cleanup)return;
                detailActive=false;
                detailCleaning=true;
                try{
                    detailCleanupAttempts++;
                    var release=BeginDetail(run.Owner,"cleanup");release.Stage("cleanup");ObserveDetail(release,"started",null,null,form==null?(bool?)null:form.IsDisposed,timer==null?(bool?)null:timerReleased);
                    try{
                        if(!timerReleased){if(timer!=null){timer.Stop();timer.Dispose();detailTimersDisposed++;}timerReleased=true;timerReleasePending=false;}
                        bool disposed=form==null || form.IsDisposed;
                        if(disposed){if(detail==form){detail=null;detailOwner=null;}if(detailCleanup==cleanup)detailCleanup=null;}
                        detailCleanupReturned++;
                        ObserveDetail(release,disposed?"released":"timer_released",null,null,form==null?(bool?)null:disposed,timer==null?(bool?)null:timerReleased);
                    }catch(Exception error){detailCleanupFailures++;lastDetailCleanupFailure=error;ObserveDetail(release,"retained",null,error,form!=null && form.IsDisposed,timerReleased);throw;}
                }finally{detailCleaning=false;}
            };
            // Protect allocation/preparation too; cleanup never replaces a failed
            // query/route/start. Error objects stay private, safe events use kinds.
            detailCleanup=cleanup;
            try{
                run.Stage("allocation");form=new Form();detail=form;
                form.Disposed+=delegate {cleanup();};form.FormClosed+=delegate {cleanup();};
                form.Text=Caption+" - 30-minute history";form.StartPosition=FormStartPosition.CenterParent;
                form.ClientSize=new Size(900,440);form.MinimumSize=new Size(560,300);form.BackColor=BackColor;
                var graph=new PerformanceGraph(Timeline,Metric,Caption,Unit,Divisor,FixedMaximum,true);
                // Attach immediately so a later palette/definition failure still
                // leaves the partial child owned by the protected Form.
                form.Controls.Add(graph);
                graph.ProfileDiskRetrySeconds=ProfileDiskRetrySeconds;
                if(SecondaryMetric!=null){if(SharedRateScale)graph.SetRatePair(SecondaryMetric,SecondaryCaption);else graph.SetSecondary(SecondaryMetric,SecondaryCaption,SecondaryUnit,secondaryFixedMaximum);graph.SecondaryColor=SecondaryColor;}
                if(TertiaryMetric!=null){graph.SetTertiary(TertiaryMetric,TertiaryCaption,TertiaryUnit,tertiaryFixedMaximum,TertiaryCapacityMetric);graph.TertiaryColor=TertiaryColor;}
                graph.ApplyPalette(BackColor,TextColor,MutedColor,GridColor);graph.Font=Font;graph.Dock=DockStyle.Fill;graph.ForeColor=ForeColor;
                timer=new Timer();detailTimersAcquired++;timerReleasePending=true;timer.Interval=2000;
                timer.Tick+=delegate {
                    if(detailActive && !timerReleased && detailCleanup==cleanup && !form.IsDisposed)
                        RefreshDetail(graph,"timer_refresh");
                };
                run.Stage("initial_refresh");RefreshDetail(graph,"initial_refresh");
                if(timerReleased || detailCleanup!=cleanup || form.IsDisposed){
                    ObserveDetail(run,"refused",null,null,form.IsDisposed,timerReleased);return null;
                }
                run.Stage("workspace_route");
                if(OpenInWorkspace!=null)OpenInWorkspace(form);
                else {var owner=FindForm();if(owner!=null)form.Show(owner);else form.Show();}
                if(timerReleased || detailCleanup!=cleanup || form.IsDisposed){
                    ObserveDetail(run,"refused",null,null,form.IsDisposed,timerReleased);return null;
                }
                run.Stage("timer_start");timer.Start();detailActive=true;ObserveDetail(run,"returned",null,null,form.IsDisposed,false);return form;
            }catch(Exception original){
                lastDetailFailure=original;Exception secondary=null;
                // ReleaseDetail also retries a Timer independently if Form.Dispose
                // fails. Retained closure identity is kept for another attempt.
                try{ReleaseDetail();}catch(Exception error){secondary=error;lastDetailCleanupFailure=error;}
                ObserveDetail(run,"failed",original,secondary,form==null?(bool?)null:form.IsDisposed,timer==null?(bool?)null:timerReleased);
                throw;
            }
        }
        protected override void OnClick(EventArgs e) { base.OnClick(e); OpenDetail(); }
        protected override void OnKeyDown(KeyEventArgs e) {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space) { OpenDetail(); e.Handled = true; }
        }
        protected override void Dispose(bool disposing) {
            if(disposing && (detail!=null || detailCleanup!=null))ReleaseDetail();
            if(disposing){OpenInWorkspace=null;ProfileDiskRetrySeconds=null;}
            history = null; window = null; secondaryWindow=null; tertiaryWindow=null; base.Dispose(disposing);
        }
    }
}
