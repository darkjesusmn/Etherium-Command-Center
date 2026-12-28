using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Drawing;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Threading;
using System.Windows.Forms;

namespace Ecc {
    public sealed class OperationSnapshot {
        public string Id, Name, ResourceKey, State, Stage, Message;
        public string WorkerState, WorkerMessage, CompletionError;
        public bool PipelineReleasePending;
        public string PipelineCleanupErrorType;
        public int Percent;
        public double ElapsedSeconds;
        public double? QueueWaitMs;
        public DateTime FinishedAtUtc;
        public bool CanCancel, DebugOnlyLog;
        public override string ToString() { return Name + " — " + State; }
    }
    public sealed class Operation {
        internal readonly object Gate = new object();
        internal string State = "Queued", Stage = "Waiting for an available operation slot", Message = "";
        internal int Percent = -1;
        internal readonly Stopwatch Clock = Stopwatch.StartNew();
        internal readonly string Work;
        internal readonly IDictionary Arguments;
        internal PowerShell Pipeline;
        internal IAsyncResult Async;
        internal volatile bool CancelRequested;
        internal bool PipelineReleasePending;
        internal string PipelineCleanupErrorType;
        internal object result;
        internal string workerState = "", workerMessage = "", completionError = "";
        internal DateTime finishedAtUtc;
        internal double QueueWaitMs;
        internal bool QueueWaitMeasured;
        internal readonly Action<Operation,string> Trace;
        public readonly string Id = Guid.NewGuid().ToString("N"), Name, ResourceKey, DiagnosticParentId;
        public readonly bool SupportsCancellation;
        public bool DebugOnlyLog;
        internal Operation(string name, string key, string work, IDictionary args, bool cancel, string parent,Action<Operation,string> trace) {
            Name=name;ResourceKey=key;Work=work;Arguments=args;SupportsCancellation=cancel;DiagnosticParentId=parent;Trace=trace;
        }
        public bool IsCancellationRequested { get { return CancelRequested; } }
        public object TakeResult() {lock(Gate){object value=result;result=null;return value;}}
        // UI apply/discard runs after the worker result was consumed. Its failure
        // cannot undo a disk commit, replace the worker's original error, or turn
        // cancellation into a failed worker. Successful work still reports an
        // overall UI failure, with the worker outcome retained independently.
        public void FailCompletion(string message) {
            lock(Gate) {
                completionError=Limit(String.IsNullOrEmpty(completionError)?message:completionError+"; "+message,2048);
                if(State!="Failed" && State!="Cancelled") {State="Failed";Stage="Failed";Message=completionError;Percent=-1;}
            }
        }
        public void ThrowIfCancellationRequested() { if(CancelRequested) throw new OperationCanceledException("Operation cancelled."); }
        private static readonly HashSet<string> safeDecisions=new HashSet<string>(StringComparer.Ordinal) {
            "server-http-resources-unconfirmed","server-http-close-calls-returned","server-http-no-resources-acquired",
            "log-history-file-awaiting-discovery",
            "folder-roots-start","folder-validation-start","folder-validation-accepted","folder-children-start","folder-children-enumerated","folder-child-limit-refused",
            "folder-results-published","folder-ui-wait-start","folder-ui-wait-cancelled","folder-ui-wait-failed","folder-ui-wait-finished",
            "discovery-roots-ready","discovery-root-start","discovery-root-failed","discovery-duplicate-skipped","discovery-game-mismatch","discovery-match-accepted","discovery-finished",
            "profile-files-enumerated","profile-file-read","profile-json-parsed","profile-schema-validated","profile-prefix-missing","profile-prefix-duplicate","profile-accepted","profile-read-failed","profile-set-ready",
            "launch-catalog-prepared","launch-parse-start","launch-parse-finished","launch-parse-failed","launch-discovery-ready",
            "config-read-start","config-read-size-refused","config-read-bytes-ready","config-read-decoded","config-save-lock-wait","config-save-lock-acquired",
            "config-save-hash-missing","config-save-external-change","config-save-size-refused","config-temp-verified","config-save-preparation-conflict","config-backup-ready","config-replace-finished","config-save-verified","config-temp-cleaned",
            "config-parse-start","config-model-ready","config-raw-fallback","config-serialize-start","config-serialize-unchanged","config-values-validated","config-serialize-failed",
            "config-roots-ready","config-files-ready","config-filter-start","config-filter-ready","config-save-generated","config-save-raw","config-raw-preparation-ready","config-action-ready","config-action-failed",
            "spawner-index-start","spawner-index-ready","spawner-filter-start","spawner-filter-matches","spawner-render-wait","spawner-render-closed","spawner-render-failed","spawner-render-ready","spawner-channel-released",
            "catalog-cache-attempt","catalog-installed-fallback","catalog-empty-refused","catalog-data-ready","catalog-context-released","catalog-pz-bundled-selected","catalog-pz-installed-selected","catalog-cache-miss","catalog-cache-portable-fallback","catalog-cache-hit","catalog-cache-invalid","catalog-cache-unreadable","catalog-cache-cancelled","catalog-cache-empty","catalog-cache-saved","catalog-cache-save-failed","catalog-minecraft-bundled","catalog-hytale-bundled","catalog-icon-cache-hit","catalog-icon-cache-rebuild","catalog-icon-cache-unavailable",
            "preview-resolve-start","preview-unavailable","preview-path-ready","preview-encoded","preview-load-failed","preview-worker-resources-released",
            "mod-scan-start","mod-enabled-count","mod-roots-ready","mod-metadata-checked","mod-metadata-errors","mod-enabled-unmatched","mod-version-rejected","mod-scripts-planned","mod-scripts-read","mod-script-errors","mod-definition-conflicts","mod-result-ready","mod-warning-count","mod-scan-failed","mod-scan-cancelled",
            "command-worker-start","command-modules-ready","command-action-send","command-action-telnet","command-action-rcon","command-action-api","command-action-stdin","command-action-pid","command-action-players","command-result-success","command-result-failed","command-worker-threw","command-worker-ms",
            "command-player-wait-start","command-player-response-ready","command-player-wait-expired","command-player-response-unavailable","command-player-log-sources","command-worker-cancelled",
            "command-transport-start","command-profile-missing","command-empty-refused","command-server-offline","command-route-rest","command-route-api","command-route-telnet","command-route-stdin-preferred","command-route-rcon","command-route-stdin",
            "command-attempt-rest","command-attempt-api","command-attempt-telnet","command-attempt-rcon","command-attempt-stdin","command-transport-success","command-transport-failed","command-transport-ms",
            "profile-command-start","profile-command-missing","profile-command-found","profile-command-save","profile-command-start-server","profile-command-stop-server","profile-command-restart-server","profile-command-status","profile-command-http","profile-command-script","profile-command-unknown-type","profile-command-success","profile-command-failed","profile-command-threw","profile-command-ms",
            "command-attempt-http","command-attempt-script",
            "discord-command-recognized","discord-command-global","discord-command-blocked","discord-command-profile-missing","discord-command-cooldown","discord-command-ack-queued","discord-command-flush-attempt","discord-command-result-queued","discord-command-result-suppressed","discord-command-threw","discord-command-ms",
            "probe-telnet-start","probe-rcon-start","probe-api-start","probe-stdin-start","probe-profile-missing","probe-offline","probe-config-refused","probe-success","probe-failed","probe-threw","probe-ms","probe-stdin-handle-ready","probe-stdin-identity-check","probe-stdin-target-missing","probe-stdin-window-missing","probe-stdin-window-ready",
            "discord-outbound-start","discord-outbound-blank","discord-bot-attempt","discord-bot-confirmed","discord-bot-failed","discord-webhook-fallback","discord-webhook-attempt","discord-webhook-confirmed","discord-webhook-failed","discord-outbound-unconfigured","discord-outbound-ms","discord-queue-dequeued","discord-flush-count","discord-flush-ms",
            "hytale-action-start","hytale-action-success","hytale-action-failed","hytale-action-threw","hytale-action-cancelled","hytale-action-ms",
            "hytale-action-refresh","hytale-action-files","hytale-action-downloaderauthstatus","hytale-action-serverauthstatus","hytale-action-serverauthlogin","hytale-action-serverauthcancel","hytale-action-downloadercommand","hytale-action-downloaderversion","hytale-action-downloadercheck","hytale-action-servercheck","hytale-action-downloaderreauthorize","hytale-action-downloaderupdate","hytale-action-serverupdate","hytale-action-search","hytale-action-link","hytale-action-checkmods","hytale-action-updatemod","hytale-action-add","hytale-action-toggle","hytale-action-delete","hytale-action-notes","hytale-action-conflicts","hytale-action-configs",
            "hytale-lease-wait","hytale-lease-acquired","hytale-lease-refused","hytale-lease-released","hytale-login-read-start","hytale-login-present","hytale-login-missing","hytale-login-invalid","hytale-login-unavailable","hytale-login-resources-released",
            "hytale-snapshot-start","hytale-snapshot-folders-missing","hytale-snapshot-mods","hytale-snapshot-ready","hytale-api-start","hytale-api-key-missing","hytale-api-attempt","hytale-api-success","hytale-api-failed","hytale-server-auth-submitted",
            "hytale-auth-reset-confirmed","hytale-auth-recovery-saved","hytale-auth-downloader-attempt","hytale-auth-credentials-accepted","hytale-auth-restore-start","hytale-auth-restore-finished","hytale-auth-prompt-cleared",
            "hytale-download-start","hytale-download-response","hytale-download-bytes","hytale-download-success","hytale-download-failed","hytale-download-cancelled","hytale-download-partial-removed","hytale-download-abort-failed","hytale-download-partial-unconfirmed","hytale-download-cleanup-failed","hytale-download-ms",
            "hytale-stage-start","hytale-stage-entries-validated","hytale-stage-files","hytale-stage-success","hytale-stage-failed","hytale-stage-cancelled","hytale-stage-ms",
            "hytale-install-start","hytale-install-created","hytale-install-updated","hytale-install-success","hytale-install-failed","hytale-install-ms","hytale-install-rollback-start","hytale-install-rollback-files","hytale-install-rollback-errors","hytale-install-rollback-finished",
            "hytale-mod-replace-start","hytale-mod-replace-refused","hytale-mod-recovery-ready","hytale-mod-replace-success","hytale-mod-rollback-start","hytale-mod-rollback-finished","hytale-mod-rollback-failed",
            "hytale-project-start","hytale-project-id-refused","hytale-project-identity-refused","hytale-project-history-incomplete","hytale-project-history-limit","hytale-project-files","hytale-project-pages","hytale-project-reject-unavailable","hytale-project-reject-identity","hytale-project-reject-format","hytale-project-reject-prerelease","hytale-project-reject-version","hytale-project-eligible","hytale-project-no-compatible-file","hytale-installed-hash-start","hytale-installed-hash-verified","hytale-installed-hash-unknown","hytale-mod-size-refused","hytale-mod-size-accepted","hytale-mod-hash-refused","hytale-mod-hash-unsupported","hytale-mod-hashes-accepted","hytale-mod-archive-accepted","hytale-mod-temp-removed",
            "hytale-process-run-start","hytale-process-auth-start","hytale-process-started","hytale-process-exit-zero","hytale-process-exit-nonzero","hytale-process-timeout","hytale-process-cancelled","hytale-process-failed","hytale-process-kill-attempt","hytale-process-kill-confirmed","hytale-process-cleanup-unconfirmed","hytale-process-handlers-detached","hytale-process-ms","hytale-auth-url-observed","hytale-auth-code-observed","hytale-auth-version-observed",
            "hytale-wait-connect","hytale-wait-read","hytale-wait-slow","hytale-wait-timeout","hytale-wait-cancelled","hytale-wait-failed","hytale-wait-ms",
            "device-capture-start","device-capture-stale-session","device-capture-code-conflict","device-prompt-published","device-deadline-shortened","device-outcome-succeeded","device-outcome-failed","device-outcome-cancelled","device-outcome-continued",
            "device-auth-required","device-auto-delivered","device-auto-failed","device-auto-cancelled","device-auto-admission-failed",
            "device-ui-reopen-request","device-ui-reopen-unavailable","device-ui-shown","device-ui-dismissed","device-ui-retired","device-ui-expired","device-ui-deadline-updated","device-ui-open-request","device-ui-open-accepted","device-ui-open-failed","device-ui-action-stale","device-ui-copy-code-request","device-ui-copy-link-request","device-ui-copy-success","device-ui-copy-failed",
            "config-ui-submit","config-ui-admitted","config-ui-refused","config-ui-replace-cancel","config-ui-result-start","config-ui-result-closed","config-ui-result-file-stale","config-ui-result-operation-stale","config-ui-apply-start","config-ui-apply-finished","config-ui-result-cancelled","config-ui-result-failed","config-ui-apply-failed","config-ui-result-cleaned","config-ui-result-ms","config-ui-filter-stale","config-ui-render-cancelled","config-ui-render-finished","config-ui-render-failed","config-ui-file-list-finished",
            "parser-owner-started","parser-owner-released","parser-generation-changed","parser-backlog-entered","parser-backlog-cleared","parser-summary-accepted","parser-summary-reset","parser-summary-profile-rejected","parser-summary-session-rejected","parser-summary-source-rejected","parser-summary-path-rejected","parser-summary-reset-rejected","parser-summary-errors","parser-summary-ms",
            "shutdown-requested","shutdown-retry","shutdown-write-blocked","shutdown-already-running","shutdown-draft-blocked","shutdown-worker-release-blocked","shutdown-worker-release-start","shutdown-worker-release-finished","shutdown-worker-release-failed","shutdown-final-close-revoked","shutdown-dependencies-changed","shutdown-dependencies-cleared","shutdown-gui-release-start","shutdown-gui-release-finished","shutdown-gui-release-failed","shutdown-servers-unconfirmed","shutdown-close-authorized","activity-debug-deferred","activity-debug-deferred-suppressed","metrics-sample-ready","server-http-start","server-http-body-written","server-http-response","server-http-failed","server-http-resources-released","server-http-ms","handoff-destination-validated","handoff-handle-released","handoff-launch-failed","handoff-launch-request","handoff-request-sent","hardware-installer-exited","hardware-installer-owned","hardware-installer-released","hardware-integrity-accepted","hardware-integrity-refused","hardware-integrity-start","hardware-signature-accepted","hardware-signature-refused","settings-cleanup-failed","settings-json-characters","settings-replacement-committed","settings-store","settings-temporary-released","settings-temporary-written","settings-write-failed","settings-write-finished","settings-write-start","process-tree-capture-start","process-tree-root-missing","process-tree-root-stale","process-tree-root-replaced","process-tree-child-reused","process-tree-capture-finished","process-tree-capture-failed","process-tree-capture-ms","profile-metrics-owned-processes-changed","profile-metrics-roots-changed","profile-metrics-quality-changed","hytale-api-http-status","hytale-api-json-failed","hytale-download-io-failed","hytale-http-connect-failed","hytale-http-dns-failed","hytale-http-failed","hytale-http-response-failed","hytale-http-status","hytale-http-timeout","hytale-http-tls-failed","image-archive-rejected","image-build-cancelled","image-build-failed","image-build-files","image-build-finished","image-build-ms","image-build-start","image-build-warnings","image-manifest-published","image-manifest-read","image-manifest-rebuild","image-stage-released","image-build-minecraft","image-build-hytale","image-build-projectzomboid","downloader-ui-cancel-accepted","downloader-ui-cancel-refused","downloader-ui-cancel-request","downloader-ui-cancel-unavailable","downloader-ui-open-accepted","downloader-ui-open-refused","downloader-ui-open-request","downloader-ui-open-unavailable","downloader-ui-prompt-cleared","downloader-ui-prompt-observed","downloader-ui-prompt-shown","downloader-ui-renew-accepted","downloader-ui-renew-declined","downloader-ui-renew-refused","downloader-ui-renew-request","dashboard-health-input-stale","dashboard-health-prepare-failed","dashboard-health-profile-missing","dashboard-health-result-stale","dashboard-health-state-changed","dashboard-owner-refused","dashboard-owner-released","dashboard-owner-started","dashboard-profile-snapshot-failed","dashboard-profile-snapshot-recovered","dashboard-profiles-pruned","dashboard-timer-cache-reused","dashboard-timer-input-stale","dashboard-timer-plan-ready","dashboard-timer-plan-partial","dashboard-timer-plan-recovered","dashboard-timer-prepare-failed","dashboard-timer-profile-missing","dashboard-timer-result-stale","metrics-backend-cim","metrics-backend-mixed","metrics-backend-native","metrics-cycle-over-budget","metrics-cycle-within-budget","metrics-interval-selected","metrics-provider-state-changed","metrics-sample-failed","metrics-sample-recovered","metrics-worker-released","metrics-worker-release-unconfirmed","metrics-worker-started","metrics-worker-stopping","monitor-crash-restart-scheduled","monitor-discovery-changed","monitor-discovery-failed","monitor-restart-suspended","monitor-started","monitor-stopped","monitor-profile-checked","monitor-profile-startup-handled","monitor-profile-idle-handled","monitor-profile-scheduled-restart-handled","monitor-profile-auto-restart-disabled","monitor-profile-failed","log-history-cancelled","log-history-display-failed","log-history-display-wait","log-history-duration","log-history-failed","log-history-file-failed","log-history-file-lines","log-history-file-start","log-history-finished","log-history-rows-published","log-history-source-failed","log-history-source-ready","log-history-source-stale","log-history-source-timeout","log-history-source-wait","log-history-start","log-source-changed","log-source-discovered","log-source-discovery-failed","log-source-discovery-ms","log-source-discovery-recovered","shutdown-disk-resources-finished","shutdown-disk-resources-retained","shutdown-disk-resources-start","shutdown-fika-stop-failed","shutdown-fika-stop-finished","shutdown-fika-stop-start","shutdown-handle-released","shutdown-handle-wait-finished","shutdown-handle-wait-start","shutdown-handoffs-release-finished","shutdown-handoffs-release-start","shutdown-hardware-release-finished","shutdown-hardware-release-start","shutdown-native-counters-retained","shutdown-operations-wait-finished","shutdown-operations-wait-start","shutdown-pipeline-end-failed","shutdown-pipeline-released","shutdown-pipeline-stop","shutdown-profile-stop-failed","shutdown-profile-stop-finished","shutdown-profile-stop-start","shutdown-reconcile-finished","shutdown-reconcile-start","shutdown-retained-resources","shutdown-runspace-released","shutdown-sequence-duration","shutdown-sequence-failed","shutdown-sequence-finished","shutdown-sequence-start","shutdown-server-resources-finished","shutdown-server-resources-start","shutdown-shared-worker-failed","shutdown-sources-stopped","shutdown-shared-listener","shutdown-shared-monitor","shutdown-shared-metrics","shutdown-shared-logtail"
        };
        // Workers supply authored identifiers and counts only, never arbitrary payload text.
        public void TraceDecision(string decision,long count) {
            if(decision==null || !safeDecisions.Contains(decision))return;
            Trace(this,"decision-"+decision+" count="+Math.Max(0,count).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        // Installer status is a signed value, not a nonnegative occurrence count.
        // Fixed field/name only; the existing bounded canonical Debug route remains authoritative.
        public void TraceInstallerExit(int? code) {
            Trace(this,"hardware-installer-exit exitStatus="+(code.HasValue?code.Value.ToString(System.Globalization.CultureInfo.InvariantCulture):"unavailable"));
        }
        public void Report(string stage) { Report(stage, -1, 0); }
        public void Report(string stage, long completed, long total) {
            lock(Gate) {
                if(State != "Running") return;
                string previousStage=Stage;int previousPercent=Percent;
                Stage=Limit(stage,240);
                Percent=(total>0 && completed>=0) ? (int)Math.Min(100,100.0*Math.Min(completed,total)/total) : -1;
                if(previousStage!=Stage || previousPercent/10!=Percent/10)Trace(this,"progress-changed");
            }
        }
        internal static string Limit(string s,int n) { return String.IsNullOrEmpty(s) ? "" : s.Substring(0,Math.Min(n,s.Length)); }
        internal void Finish(string state,string message) { lock(Gate) { State=state;Message=Limit(message,2048);workerState=State;workerMessage=Message;Stage=state;Percent=state=="Succeeded"||state=="Completed"?100:-1;Clock.Stop();finishedAtUtc=DateTime.UtcNow; } }
        public OperationSnapshot Snapshot() { lock(Gate) { return new OperationSnapshot { Id=Id,Name=Name,ResourceKey=ResourceKey,State=State,Stage=Stage,Message=Message,WorkerState=workerState,WorkerMessage=workerMessage,CompletionError=completionError,PipelineReleasePending=PipelineReleasePending,PipelineCleanupErrorType=PipelineCleanupErrorType,Percent=Percent,ElapsedSeconds=Clock.Elapsed.TotalSeconds,QueueWaitMs=QueueWaitMeasured?(double?)QueueWaitMs:null,FinishedAtUtc=finishedAtUtc,DebugOnlyLog=DebugOnlyLog,CanCancel=!CancelRequested&&(State=="Queued"||(State=="Running"&&SupportsCancellation)) }; } }
    }
    public sealed class OperationAdmission {
        public bool Accepted;
        public string Reason;
        public Operation Operation;
    }
    public sealed class OperationManager : IDisposable {
        private readonly object gate = new object();
        private readonly Queue<Operation> pending = new Queue<Operation>();
        private readonly List<Operation> active = new List<Operation>(), history = new List<Operation>();
        private readonly Dictionary<string,Operation> resources = new Dictionary<string,Operation>(StringComparer.OrdinalIgnoreCase);
        private readonly Thread thread;
        private readonly int concurrency,queueLimit;
        private RunspacePool pool;
        private bool accepting=true, finished;
        private readonly IDictionary debugState;
        private readonly ConcurrentQueue<string> debugEvents=new ConcurrentQueue<string>();
        // Fixed authored progress labels only; formatted/dynamic stage contents stay private.
        private static readonly HashSet<string> safeDebugStages=new HashSet<string>(StringComparer.Ordinal) {
            "Applying diagnostic recorder setting",
            "Verifying stopped REC storage and copying capture files",
            "Copying stopped REC capture",
            "Inspecting ECC-owned log files",
            "Draining accepted log records",
            "Draining REC and acquiring storage ownership",
            "Removing verified ECC log files",
            "Restoring REC storage and log writers",
            "Archiving console transcript",
            "Building command list",
            "Cancelled",
            "Checking CPU sensor installer integrity",
            "Checking CPU sensor installer signature",
            "Checking existing profiles",
            "Checking profile and server process",
            "Checking server ownership before profile removal",
            "Completed",
            "Creating replacement Discord listener",
            "Discovering server files and generating profile",
            "Displaying discovered config files",
            "Displaying folders",
            "Displaying generated settings",
            "Displaying installed Hytale mods",
            "Displaying recent log lines",
            "Displaying spawn matches",
            "Failed",
            "Finding drives and folder shortcuts",
            "Finding matching spawn entries",
            "Finding server INI files",
            "Finishing command layout",
            "Inspecting console transcript",
            "Installing CPU sensor driver; waiting for the installer to exit",
            "Installing images (finishing this commit before closing)",
            "Launching server process",
            "Loading image tools",
            "Loading server controls",
            "Preparing command connection",
            "Observing ECC activity",
            "Preparing command help",
            "Preparing operation",
            "Preparing restart and player announcements",
            "Preparing safe shutdown and player announcements",
            "Preparing searchable spawn entries",
            "Preparing settings snapshot",
            "Reading command catalog",
            "Reading installed spawn definitions",
            "Reading launch argument catalog",
            "Reading recorder preference",
            "Reading spawn preview",
            "Replacing settings file",
            "Requesting permission to install CPU sensor driver",
            "Sending the server save request",
            "Settings written",
            "Stopping previous Discord listener and releasing its resources",
            "Stopping the server process",
            "Succeeded",
            "Validating and preparing profile save",
            "Validating and serializing new profile",
            "Validating extracted images",
            "Waiting for an available operation slot",
            "Waiting for background log discovery",
            "Waiting for CPU sensor installer to finish; driver installation will not be interrupted.",
            "Waiting for mod list display",
            "Waiting for online-player response",
            "Waiting for replacement Discord listener to begin polling",
            "Waiting for saves before stopping the server",
            "Waiting to release owned Hytale downloader",
            "Writing settings file"
        };
        private long suppressedDebug;
        private int pendingDebug;
        public bool DebugEnabled {
            get {try{var settings=debugState==null?null:debugState["Settings"] as IDictionary;return settings!=null && (settings.Contains("DebugMode")?Object.Equals(settings["DebugMode"],true):Object.Equals(settings["EnableDebugLogging"],true));}catch{return false;}}
        }
        // Native threads publish fixed metadata only. No PowerShell callback, UI call or file IO.
        private void DebugTrace(Operation op,string stage) {
            bool reserved=false;
            try {
                if(!DebugEnabled)return;
                if(Interlocked.Increment(ref pendingDebug)>512){Interlocked.Decrement(ref pendingDebug);Interlocked.Increment(ref suppressedDebug);return;}
                reserved=true;
                string details="event="+stage+" managedThread="+Thread.CurrentThread.ManagedThreadId;
                if(op!=null){lock(op.Gate){details+=" operation="+op.Id+" stage="+(safeDebugStages.Contains(op.Stage)?op.Stage:"dynamic-stage-details-withheld")+" state="+op.State+" percent="+op.Percent+" elapsedMs="+op.Clock.Elapsed.TotalMilliseconds.ToString("F1",System.Globalization.CultureInfo.InvariantCulture)+" queueWaitMs="+op.QueueWaitMs.ToString("F1",System.Globalization.CultureInfo.InvariantCulture);}}
                debugEvents.Enqueue("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"][DEBUG][OperationFlow] "+details);reserved=false;
            }catch{} // Diagnostics must preserve execution and failure behavior.
            finally{if(reserved)Interlocked.Decrement(ref pendingDebug);}
        }
        public string[] DrainDebugEvents(int maximum) {
            if(maximum<1 || maximum>512)throw new ArgumentOutOfRangeException("maximum");
            var lines=new List<string>();string entry;bool enabled=DebugEnabled;
            while(lines.Count<maximum && debugEvents.TryDequeue(out entry)){Interlocked.Decrement(ref pendingDebug);if(enabled)lines.Add(entry);}
            long suppressed=Interlocked.Exchange(ref suppressedDebug,0);
            if(enabled && suppressed>0)lines.Add("["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"][DEBUG][OperationFlow] event=diagnostic-capacity-suppressed count="+suppressed);
            return lines.ToArray();
        }
        public void RecordUiDebugEvent(string id,string stage) {
            switch(stage){case "ui-result-apply-start":case "ui-result-applied":case "ui-result-apply-failed":case "ui-result-discard-start":case "ui-result-discarded":case "ui-result-discard-failed":break;default:return;}
            var op=Find(id);if(op!=null)DebugTrace(op,stage);
        }
        // Correlation only: no pipeline, resource reservation, history entry or new worker.
        public Operation CreateCommandTrace() {
            if(!DebugEnabled)return null;
            return new Operation("","","",null,false,"",DebugTrace) { State="Running",Stage="Observing ECC activity" };
        }
        public string Failure { get; private set; }
        public OperationManager(int workers,int maxQueued) : this(workers,maxQueued,null) { }
        public OperationManager(int workers,int maxQueued,IDictionary state) {
            if(workers<1||workers>4||maxQueued<1||maxQueued>64) throw new ArgumentOutOfRangeException();
            concurrency=workers;queueLimit=maxQueued;
            debugState=state;
            thread=new Thread(Run);thread.IsBackground=true;thread.Name="ECC operation coordinator";thread.Start();
        }
        public bool IsIdle { get { lock(gate) { return active.Count==0&&pending.Count==0; } } }
        public Dictionary<string,object> GetDiagnosticRetention() {
            if(!Monitor.TryEnter(gate))return null;
            try { return new Dictionary<string,object>{{"active",active.Count},{"pending",pending.Count},{"history",history.Count},{"resources",resources.Count},{"debugPending",Math.Max(0,Interlocked.CompareExchange(ref pendingDebug,0,0))}}; }
            finally { Monitor.Exit(gate); }
        }
        public bool IsAccepting { get {lock(gate){return accepting;}} }
        public bool CanAccept { get {lock(gate){return accepting&&pending.Count<queueLimit&&resources.Count<queueLimit+concurrency;}} }
        public bool IsFinished { get { lock(gate) { return finished; } } }
        public OperationAdmission Submit(string name,string key,string work,IDictionary args,bool cancel,string parent) {
            long started=System.Diagnostics.Stopwatch.GetTimestamp();
            string outcome="failed";
            string remedy="The scheduler could not reserve a task. Check that the task has a name, resource and worker before submitting again.";
            try {
                var result=SubmitCore(name, key, work, args, cancel, parent);
                outcome=result.Accepted?"completed":"refused";
                // Report only the known admission decision. A service failure can
                // contain private exception text, so never forward its raw reason.
                if(!result.Accepted){
                    if(result.Operation!=null)remedy="This resource already has an active or queued operation. Check Operations for its result before submitting another request.";
                    else if(result.Reason=="The operation queue is full. Wait for current work to finish.")
                        remedy="No operation slot is free. Open Operations and wait for a task to finish before retrying.";
                    else remedy="The operation service is no longer accepting work. Check shutdown and worker status before restarting ECC.";
                }
                return result;
            } finally {
                try {
                    var report=System.AppDomain.CurrentDomain.GetData("Ecc.ClassicOperation") as System.Action<string,string,string,long,string>;
                    if(report!=null)report("Operations.cs","Queue a background operation and reserve its resource",remedy,started,outcome);
                } catch { }
            }
        }
        private OperationAdmission SubmitCore(string name,string key,string work,IDictionary args,bool cancel,string parent) {
            if(String.IsNullOrWhiteSpace(name)||String.IsNullOrWhiteSpace(key)||String.IsNullOrWhiteSpace(work)) throw new ArgumentException("An operation needs a name, resource key and worker script.");
            lock(gate) {
                if(!accepting) {DebugTrace(null,"admission-refused-closing");return new OperationAdmission { Reason=String.IsNullOrEmpty(Failure)?"ECC is closing; new work cannot be started.":"Operation service unavailable: "+Failure };}
                Operation existing;
                if(resources.TryGetValue(key,out existing)) {DebugTrace(existing,"admission-refused-resource-busy");return new OperationAdmission {Operation=existing,Reason="An operation for this profile or resource is already queued or running."};}
                // Unconfirmed pipeline releases still own their resource keys and
                // count against the existing total admission capacity.
                if(pending.Count>=queueLimit || resources.Count>=queueLimit+concurrency) {DebugTrace(null,"admission-refused-queue-full");return new OperationAdmission {Reason="The operation queue is full. Wait for current work to finish."};}
                Operation op=new Operation(Operation.Limit(name,160),key,work,args==null?new Hashtable():new Hashtable(args),cancel,parent,DebugTrace);
                pending.Enqueue(op);resources[key]=op;
                DebugTrace(op,"admitted-to-queue");
                return new OperationAdmission {Accepted=true,Operation=op};
            }
        }
        public bool Cancel(string id) {
            lock(gate) {
                foreach(Operation op in resources.Values) if(op.Id==id) {
                    OperationSnapshot s=op.Snapshot();
                    if(!s.CanCancel) {DebugTrace(op,"cancel-refused-state");return false;}
                    op.CancelRequested=true;
                    DebugTrace(op,"cancel-requested");
                    return true;
                }
                return false;
            }
        }
        public void BeginShutdown() { lock(gate) {if(accepting)DebugTrace(null,"shutdown-admission-closed");accepting=false;foreach(Operation op in pending) op.CancelRequested=true;foreach(Operation op in active) if(op.SupportsCancellation) op.CancelRequested=true; } }
        public OperationSnapshot[] GetSnapshots() {
            lock(gate) {
                List<OperationSnapshot> list=new List<OperationSnapshot>();
                foreach(Operation op in active) list.Add(op.Snapshot());
                foreach(Operation op in pending) list.Add(op.Snapshot());
                for(int i=history.Count-1;i>=0;i--) list.Add(history[i].Snapshot());
                return list.ToArray();
            }
        }
        public Operation Find(string id) {lock(gate){foreach(Operation op in resources.Values)if(op.Id==id)return op;foreach(Operation op in history)if(op.Id==id)return op;return null;}}
        // The coordinator owns the pipeline. After EndInvoke, release is a
        // separate outcome. Never consume a result again to retry disposal.
        private bool ReleasePipeline(Operation op) {
            try {
                if(op.Pipeline!=null)op.Pipeline.Dispose();
                op.Pipeline=null;
                lock(op.Gate){op.PipelineReleasePending=false;}
                return true;
            } catch(Exception error) {
                lock(op.Gate){
                    op.PipelineReleasePending=true;
                    if(op.PipelineCleanupErrorType==null)op.PipelineCleanupErrorType=error.GetBaseException().GetType().FullName;
                }
                DebugTrace(op,"worker-pipeline-release-pending");
                return false;
            } finally {
                op.Async=null;
                op.Arguments.Clear();
            }
        }
        private void Archive(Operation op) {
            if(!op.PipelineReleasePending)resources.Remove(op.ResourceKey);
            history.Add(op);
            DebugTrace(op,op.PipelineReleasePending?"resource-retained-cleanup-pending":"resource-released-history-retained");
            if(history.Count>50) {history.RemoveAt(0);DebugTrace(null,"oldest-result-history-evicted");}
        }
        private const string Wrapper=@"param($Operation,$Arguments,$Work)
$ErrorActionPreference='Stop'
$span=$null
if('Ecc.Diagnostics' -as [type]){try{$span=[Ecc.Diagnostics]::Begin('worker:managed-operation','Operations.cs',$Operation.DiagnosticParentId)}catch{}}
try { $Operation.ThrowIfCancellationRequested(); & ([scriptblock]::Create($Work)) -Operation $Operation -Arguments $Arguments }
catch {
    # Classify before optional publication. The original worker error owns
    # the pipeline result, even when exception recording itself fails.
    if($span){
        $cause=$_.Exception.GetBaseException()
        $span.Outcome='exception'
        try{[Ecc.Diagnostics]::Error($span,$cause.GetType().FullName,$null)}catch{}
        if($cause -is [OperationCanceledException]){$span.Outcome='cancelled'}
    }
    throw
}
finally { if($span){try{[Ecc.Diagnostics]::End($span)}catch{}} }";
        private void Run() {
            try {
                pool=RunspaceFactory.CreateRunspacePool(1,concurrency);pool.ApartmentState=ApartmentState.MTA;pool.ThreadOptions=PSThreadOptions.ReuseThread;pool.Open();
                DebugTrace(null,"worker-pool-ready");
                while(true) {
                    lock(gate) {
                        int waiting=pending.Count;
                        for(int i=0;i<waiting;i++) {
                            Operation op=pending.Dequeue();
                            if(op.CancelRequested) {op.QueueWaitMs=op.Clock.Elapsed.TotalMilliseconds;op.QueueWaitMeasured=true;op.Finish("Cancelled","Cancelled before work started.");op.Arguments.Clear();DebugTrace(op,"cancelled-before-dispatch");Archive(op);}
                            else pending.Enqueue(op);
                        }
                        for(int i=active.Count-1;i>=0;i--) if(active[i].Async.IsCompleted) {
                            Operation op=active[i];
                            try {
                                PSDataCollection<PSObject> output=op.Pipeline.EndInvoke(op.Async);
                                if(op.Pipeline.HadErrors) op.Finish("Failed",op.Pipeline.Streams.Error[0].ToString());
                                else {
                                    PSObject last=output.Count>0?output[output.Count-1]:null;
                                    lock(op.Gate){op.result=last;}
                                    object success=null,message=null;
                                    if(last!=null) {
                                        IDictionary dict=last.BaseObject as IDictionary;
                                        if(dict!=null) {success=dict["Success"];message=dict["Message"];}
                                        else {if(last.Properties["Success"]!=null)success=last.Properties["Success"].Value;if(last.Properties["Message"]!=null)message=last.Properties["Message"].Value;}
                                    }
                                    if(success is bool) op.Finish((bool)success?"Succeeded":"Failed",Convert.ToString(message));
                                    else op.Finish("Completed",message==null?"Work returned without a reported success result.":Convert.ToString(message));
                                }
                            } catch(Exception ex) {
                                // A concurrent cancellation request cannot turn an unrelated
                                // exception into cancellation because of words in its message.
                                bool cancelled=ex.GetBaseException() is OperationCanceledException;
                                op.Finish(cancelled?"Cancelled":"Failed",ex.Message);
                            } finally {if(ReleasePipeline(op))DebugTrace(op,"worker-finished-pipeline-and-arguments-released");}
                            active.RemoveAt(i);Archive(op);
                        }
                        while(active.Count<concurrency&&pending.Count>0) {
                            Operation op=pending.Dequeue();
                            try {
                                lock(op.Gate) {op.QueueWaitMs=op.Clock.Elapsed.TotalMilliseconds;op.QueueWaitMeasured=true;op.State="Running";op.Stage="Preparing operation";}
                                op.Pipeline=PowerShell.Create();op.Pipeline.RunspacePool=pool;
                                op.Pipeline.AddScript(Wrapper).AddArgument(op).AddArgument(op.Arguments).AddArgument(op.Work);
                                op.Async=op.Pipeline.BeginInvoke();active.Add(op);
                                DebugTrace(op,"worker-dispatched");
                            } catch(Exception ex) {op.Finish("Failed",ex.Message);ReleasePipeline(op);DebugTrace(op,"worker-dispatch-failed");Archive(op);}
                        }
                        if(!accepting&&active.Count==0&&pending.Count==0) break;
                    }
                    Thread.Sleep(50);
                }
            } catch(Exception ex) {
                lock(gate) {
                    Failure=ex.Message;accepting=false;DebugTrace(null,"worker-pool-failed");
                    foreach(Operation op in pending) {op.Finish("Failed","Operation service failed: "+ex.Message);op.Arguments.Clear();Archive(op);}pending.Clear();
                    foreach(Operation op in active) {
                        try {op.Pipeline.EndInvoke(op.Async);}catch{}
                        finally {ReleasePipeline(op);op.Finish("Failed","Operation service failed: "+ex.Message);Archive(op);}
                    }
                    active.Clear();
                }
            } finally {if(pool!=null)pool.Dispose();DebugTrace(null,"worker-pool-disposed");lock(gate){finished=true;}}
        }
        // Waiting and relinquishing results are separate. The UI gets one
        // final delivery/discard pass between these calls on orderly shutdown.
        public void WaitForShutdown() { BeginShutdown();if(Thread.CurrentThread!=thread)thread.Join(); }
        public void Dispose() {
            WaitForShutdown();
            lock(gate){
                foreach(Operation op in history)op.TakeResult();
                // The bounded registry retains unsuccessful releases, including
                // operations since evicted from history. Retry only their disposal.
                foreach(Operation op in new List<Operation>(resources.Values)){
                    if(op.PipelineReleasePending && ReleasePipeline(op))resources.Remove(op.ResourceKey);
                }
                if(resources.Count!=0)throw new InvalidOperationException("Operation pipeline cleanup is still pending.");
            }
        }
    }
    public sealed class OperationView : UserControl {
        private readonly OperationManager manager;
        public readonly ComboBox Selector=new ComboBox();
        public readonly Label StageLabel=new Label(), SummaryLabel=new Label();
        public readonly Label Details=new Label();
        public readonly ProgressBar Bar=CreateBar();
        private static ProgressBar CreateBar() {
            foreach(var assembly in AppDomain.CurrentDomain.GetAssemblies()) {
                var type=assembly.GetType("Ecc.ThemeProgressBar",false);
                if(type!=null)return (ProgressBar)Activator.CreateInstance(type);
            }
            return new ProgressBar();
        }
        public readonly Button CancelWorkButton=new Button();
        private readonly System.Windows.Forms.Timer timer=new System.Windows.Forms.Timer();
        private string selectedId;
        private string notice="",listingSignature="";
        private bool rebuilding;
        private DateTime noticeUntil;
        private bool compact, sizingStatus;
        private TableLayoutPanel compactLayout;
        private FlowLayoutPanel footerStatistics;
        private readonly Label footerStatsText=new Label();
        private Label footerPlayers,footerBot;
        private string footerSizingKey="";
        private readonly ToolTip tips=new ToolTip();
        private StatusStrip statusOwner;
        private ToolStripStatusLabel stats;
        private ToolStripControlHost statusHost;
        private ListView desktopList;
        // The shell hosts this control; the existing operation strip owns the
        // refresh cadence and snapshots. Selecting a row cannot cancel work.
        public ListView CreateDesktopList() {
            if(IsDisposed||Disposing)throw new ObjectDisposedException("OperationView");
            if(desktopList!=null)return desktopList;
            var list=new ListView {
                Name="EccDesktopOperations",AccessibleName="Operations and recent results",
                View=View.Details,FullRowSelect=true,MultiSelect=false,HideSelection=false,
                HeaderStyle=ColumnHeaderStyle.Nonclickable,LabelEdit=false,TabStop=true,
                BackColor=BackColor,ForeColor=ForeColor
            };
            list.Columns.Add("Operation",200);
            list.Columns.Add("State",108);
            list.Columns.Add("Stage",280);
            list.Columns.Add("Progress",90,HorizontalAlignment.Right);
            list.Disposed+=DesktopListDisposed;
            list.ClientSizeChanged+=SizeDesktopList;
            desktopList=list;
            SizeDesktopList(list,EventArgs.Empty);
            return list;
        }
        private void DesktopListDisposed(object sender,EventArgs e) {
            var list=(ListView)sender;
            list.Disposed-=DesktopListDisposed;
            list.ClientSizeChanged-=SizeDesktopList;
            if(desktopList==list)desktopList=null;
        }
        private void SizeDesktopList(object sender,EventArgs e) {
            var list=(ListView)sender;
            if(list.IsDisposed||list.Disposing||list.Columns.Count!=4)return;
            int space=Math.Max(316,list.ClientSize.Width-202-SystemInformation.VerticalScrollBarWidth);
            int nameWidth=space*2/5;
            if(list.Columns[0].Width!=nameWidth)list.Columns[0].Width=nameWidth;
            if(list.Columns[2].Width!=space-nameWidth)list.Columns[2].Width=space-nameWidth;
        }
        private static void SetCell(ListViewItem row,int column,string text) {
            if(row.SubItems[column].Text!=text)row.SubItems[column].Text=text;
        }
        private void RenderDesktopList(OperationSnapshot[] items) {
            var list=desktopList;
            if(list==null||list.IsDisposed||list.Disposing||!list.Visible||!list.IsHandleCreated)return;
            bool changed=list.Items.Count!=items.Length;
            for(int i=0;!changed&&i<items.Length;i++)changed=(string)list.Items[i].Tag!=items[i].Id;
            string selection=null,focus=null,top=null;
            if(changed){
                if(list.SelectedItems.Count>0)selection=(string)list.SelectedItems[0].Tag;
                if(list.FocusedItem!=null)focus=(string)list.FocusedItem.Tag;
                var first=list.TopItem;
                if(first!=null&&first.Index>0)top=(string)first.Tag;
                list.BeginUpdate();
            }
            try {
                while(list.Items.Count>items.Length)list.Items.RemoveAt(list.Items.Count-1);
                for(int i=0;i<items.Length;i++){
                    var item=items[i];
                    string progress=item.Percent<0?"—":item.Percent+"%";
                    if(i>=list.Items.Count){
                        list.Items.Add(new ListViewItem(new[]{item.Name,item.State,item.Stage,progress}){Tag=item.Id});
                        continue;
                    }
                    var row=list.Items[i];
                    if((string)row.Tag!=item.Id)row.Tag=item.Id;
                    SetCell(row,0,item.Name);SetCell(row,1,item.State);
                    SetCell(row,2,item.Stage);SetCell(row,3,progress);
                }
            } finally {if(changed)list.EndUpdate();}
            if(!changed)return;
            list.SelectedItems.Clear();
            for(int i=0;i<items.Length;i++){
                if(items[i].Id==selection)list.Items[i].Selected=true;
                if(items[i].Id==focus)list.Items[i].Focused=true;
                if(items[i].Id==top)list.TopItem=list.Items[i];
            }
        }
        public string BatchStatus="";
        public OperationView(OperationManager service,Color background,Color foreground) {
            manager=service;Name="EccOperationsStrip";Size=new Size(660,100);BackColor=background;ForeColor=foreground;
            TableLayoutPanel layout=new TableLayoutPanel();layout.Dock=DockStyle.Fill;layout.Padding=new Padding(6,2,6,2);layout.ColumnCount=1;layout.RowCount=4;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            int[] heights={26,22,20,0};
            for(int i=0;i<heights.Length;i++)layout.RowStyles.Add(new RowStyle(i==3?SizeType.Percent:SizeType.Absolute,i==3?100:heights[i]));
            Controls.Add(layout);
            TableLayoutPanel heading=new TableLayoutPanel();heading.Dock=DockStyle.Fill;heading.Margin=new Padding(0);heading.ColumnCount=3;
            heading.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,60));heading.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,40));heading.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,110));
            SummaryLabel.Dock=DockStyle.Fill;SummaryLabel.AutoEllipsis=true;SummaryLabel.TextAlign=ContentAlignment.MiddleLeft;
            Selector.Dock=DockStyle.Fill;Selector.DropDownStyle=ComboBoxStyle.DropDownList;Selector.BackColor=background;Selector.ForeColor=foreground;
            StageLabel.Dock=DockStyle.Fill;StageLabel.AutoEllipsis=true;Bar.Dock=DockStyle.Fill;
            Details.Dock=DockStyle.Fill;Details.AutoEllipsis=true;Details.BackColor=background;Details.ForeColor=foreground;
            CancelWorkButton.Text="Cancel selected";CancelWorkButton.Dock=DockStyle.Fill;
            heading.Controls.Add(Selector,0,0);heading.Controls.Add(SummaryLabel,1,0);heading.Controls.Add(CancelWorkButton,2,0);
            layout.Controls.Add(heading,0,0);layout.Controls.Add(StageLabel,0,1);layout.Controls.Add(Bar,0,2);layout.Controls.Add(Details,0,3);
            Selector.SelectedIndexChanged+=delegate {if(!rebuilding&&Selector.SelectedItem!=null){selectedId=((OperationSnapshot)Selector.SelectedItem).Id;notice="";}Render();};
            CancelWorkButton.Click+=delegate {if(selectedId!=null)manager.Cancel(selectedId);Render();};
            timer.Interval=150;timer.Tick+=delegate{Render();};timer.Start();Render();
        }
        public void SelectOperation(string id) {selectedId=id;notice="";Render();}
        public void AttachToStatusStrip(StatusStrip strip,ToolStripStatusLabel statistics) {
            if(compact)return;
            compact=true;statusOwner=strip;stats=statistics;Font=statistics.Font;
            Selector.Parent.Controls.Remove(Selector);SummaryLabel.Parent.Controls.Remove(SummaryLabel);
            StageLabel.Parent.Controls.Remove(StageLabel);Bar.Parent.Controls.Remove(Bar);
            Details.Parent.Controls.Remove(Details);CancelWorkButton.Parent.Controls.Remove(CancelWorkButton);
            foreach(Control control in new List<Control>(GetControls())){Controls.Remove(control);control.Dispose();}
            compactLayout=new TableLayoutPanel();compactLayout.Dock=DockStyle.Fill;compactLayout.Padding=new Padding(2,0,2,0);compactLayout.Margin=new Padding(0);compactLayout.ColumnCount=5;compactLayout.RowCount=1;
            compactLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,27));
            compactLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,126));
            compactLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,104));
            compactLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,73));
            compactLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,0));
            compactLayout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            footerStatistics=new FlowLayoutPanel();footerStatistics.Name="FooterPlayerBotStatus";
            footerStatistics.Dock=DockStyle.Fill;footerStatistics.WrapContents=false;footerStatistics.Margin=new Padding(0);footerStatistics.Padding=new Padding(0);footerStatistics.BackColor=Color.Transparent;
            footerStatsText.Name="EccFooterStatistics";footerStatsText.AutoEllipsis=true;footerStatsText.TextAlign=ContentAlignment.MiddleLeft;footerStatsText.Margin=new Padding(0,0,6,0);footerStatsText.BackColor=Color.Transparent;
            footerStatistics.Controls.Add(footerStatsText);
            Selector.Margin=new Padding(2,0,4,0);Selector.DropDownWidth=500;
            SummaryLabel.Margin=new Padding(2,0,2,0);StageLabel.Margin=new Padding(4,0,2,0);StageLabel.TextAlign=ContentAlignment.MiddleLeft;
            Bar.Margin=new Padding(2,5,2,5);CancelWorkButton.Margin=new Padding(2,0,0,0);CancelWorkButton.Text="Cancel";
            compactLayout.Controls.Add(footerStatistics,0,0);compactLayout.Controls.Add(SummaryLabel,1,0);compactLayout.Controls.Add(Bar,2,0);compactLayout.Controls.Add(StageLabel,3,0);compactLayout.Controls.Add(CancelWorkButton,4,0);
            Controls.Add(compactLayout);Height=24;Dock=DockStyle.None;
            statusHost=new ToolStripControlHost(this);statusHost.AutoSize=false;statusHost.Margin=new Padding(0);statusHost.Padding=new Padding(0);
            stats.AutoSize=false;stats.Visible=false;strip.Height=28;strip.Items.Add(statusHost);
            strip.SizeChanged+=ResizeStatusHost;stats.TextChanged+=ResizeStatusHost;
            ResizeStatusHost(null,EventArgs.Empty);Render();
        }
        private Control[] GetControls(){Control[] controls=new Control[Controls.Count];Controls.CopyTo(controls,0);return controls;}
        public void AttachFooterMetrics(Label players,Label bot) {
            if(!compact || players==null || bot==null || footerPlayers!=null)throw new InvalidOperationException("Footer metrics require one initialized compact owner.");
            footerPlayers=players;footerBot=bot;
            foreach(var label in new[]{players,bot}){
                label.AutoSize=false;label.TextAlign=ContentAlignment.MiddleLeft;label.Margin=new Padding(0,0,6,0);label.BackColor=Color.Transparent;
                footerStatistics.Controls.Add(label);label.TextChanged+=ResizeStatusHost;
            }
            ResizeStatusHost(null,EventArgs.Empty);
        }
        private void ResizeStatusHost(object sender,EventArgs e){
            if(sizingStatus||IsDisposed||statusOwner==null)return;
            sizingStatus=true;
            try{
                int available=statusOwner.ClientSize.Width-statusOwner.Padding.Horizontal-8;
                foreach(ToolStripItem item in statusOwner.Items)if(item!=stats&&item!=statusHost&&item.Available)available-=item.Width+item.Margin.Horizontal;
                bool active=Bar.Visible || CancelWorkButton.Visible || StageLabel.Text.Length>0;
                string key=available+"|"+Font.Name+"|"+Font.Size+"|"+Font.Style+"|"+ForeColor.ToArgb()+"|"+stats.Text+"|"+(footerPlayers==null?"":footerPlayers.Text)+"|"+(footerBot==null?"":footerBot.Text)+"|"+SummaryLabel.Text+"|"+active;
                if(key==footerSizingKey)return;
                int rowHeight=Math.Max(24,TextRenderer.MeasureText("Ag",Font).Height+6);
                statusOwner.AutoSize=false;statusOwner.Height=rowHeight+statusOwner.Padding.Vertical+4;
                int metricWidth=0;
                foreach(var label in new[]{footerPlayers,footerBot})if(label!=null){label.Font=Font;label.Height=rowHeight;label.Width=TextRenderer.MeasureText(label.Text,Font).Width+4;metricWidth+=label.Width+label.Margin.Horizontal;}
                footerStatsText.Font=Font;footerStatsText.ForeColor=ForeColor;footerStatsText.Text=stats.Text;footerStatsText.Height=rowHeight;
                int desired=TextRenderer.MeasureText(stats.Text,Font).Width+20+metricWidth;
                int countsWidth=TextRenderer.MeasureText(SummaryLabel.Text,Font).Width+10;
                int operationRoom=countsWidth+(Bar.Visible?104:0)+(CancelWorkButton.Visible?60:0)+(active?120:8);
                int room=Math.Max(1,Math.Min(desired,available-operationRoom));
                compactLayout.ColumnStyles[0].SizeType=SizeType.Absolute;compactLayout.ColumnStyles[0].Width=room;
                footerStatsText.Width=Math.Max(1,room-metricWidth-6);
                tips.SetToolTip(footerStatsText,stats.Text);
                compactLayout.ColumnStyles[1].Width=countsWidth;
                statusHost.Size=new Size(Math.Max(1,available),rowHeight);
                statusOwner.PerformLayout();
                footerSizingKey=key;
            }finally{sizingStatus=false;}
        }
        public void SetNotice(string text) {notice=text;noticeUntil=DateTime.UtcNow.AddSeconds(10);Render();}
        public void Render() {
            if(IsDisposed||rebuilding)return;
            OperationSnapshot[] items=manager.GetSnapshots();OperationSnapshot selected=null;
            if(desktopList!=null)RenderDesktopList(items);
            int running=0,queued=0;
            string signature="";
            foreach(OperationSnapshot item in items){signature+=item.Id+item.State;if(item.State=="Running")running++;if(item.State=="Queued")queued++;if(item.Id==selectedId)selected=item;}
            if(compact && (selected==null || selected.IsTerminal())) { foreach(OperationSnapshot item in items) if(!item.IsTerminal()) { selected=item;selectedId=item.Id;break; } }
            // A compact footer has no selector. Show the newest completion even
            // when a job both starts and finishes between two render ticks.
            if(compact && running==0 && queued==0) {
                foreach(OperationSnapshot item in items)
                    if(selected==null || item.FinishedAtUtc>selected.FinishedAtUtc) selected=item;
                selectedId=selected==null?null:selected.Id;
            }
            if(selected==null&&items.Length>0){selected=items[0];selectedId=selected.Id;}
            if(signature!=listingSignature) {
                rebuilding=true;Selector.BeginUpdate();
                try {Selector.Items.Clear();foreach(OperationSnapshot item in items)Selector.Items.Add(item);listingSignature=signature;}
                finally {Selector.EndUpdate();rebuilding=false;}
            }
            rebuilding=true;
            try {for(int i=0;i<Selector.Items.Count;i++)if(((OperationSnapshot)Selector.Items[i]).Id==selectedId)Selector.SelectedIndex=i;}
            finally {rebuilding=false;}
            SummaryLabel.Text=(compact?"Tasks: ":"")+running+" running · "+queued+" queued"+(compact?"":(BatchStatus.Length>0?" · "+BatchStatus:" · recent results retained"));
            tips.SetToolTip(SummaryLabel,SummaryLabel.Text+(BatchStatus.Length>0?" · "+BatchStatus:"")+(compact?"":" · recent actions available in the selector"));
            if(compact) {
                Selector.Visible=false;
                if(DateTime.UtcNow>=noticeUntil)notice="";
                bool active=running>0||queued>0||BatchStatus.Length>0;
                bool recent=selected!=null&&selected.FinishedAtUtc!=DateTime.MinValue&&(DateTime.UtcNow-selected.FinishedAtUtc).TotalSeconds<8;
                Bar.Visible=active;
                compactLayout.ColumnStyles[2].Width=active?104:0;
                ResizeStatusHost(null,EventArgs.Empty);
                if(running==0&&queued==0&&BatchStatus.Length>0){
                    StageLabel.Text=notice.Length>0?notice+" · "+BatchStatus:BatchStatus;
                    StageLabel.ForeColor=notice.Length>0?Color.Tomato:ForeColor;
                    Details.Text=StageLabel.Text;tips.SetToolTip(StageLabel,StageLabel.Text);
                    Bar.Style=ProgressBarStyle.Marquee;Bar.Value=0;
                    CancelWorkButton.Visible=false;CancelWorkButton.Enabled=false;compactLayout.ColumnStyles[4].Width=0;return;
                }
                if(!active&&!recent) {
                    StageLabel.Text=notice;Details.Text=notice;StageLabel.ForeColor=notice.Length>0?Color.Tomato:ForeColor;Bar.Style=ProgressBarStyle.Continuous;Bar.Value=0;
                    tips.SetToolTip(StageLabel,notice);tips.SetToolTip(Selector,"");
                    CancelWorkButton.Visible=false;CancelWorkButton.Enabled=false;compactLayout.ColumnStyles[4].Width=0;return;
                }
            }
            if(selected==null){StageLabel.Text=notice.Length>0?notice:"No operations yet.";Details.Text=notice;tips.SetToolTip(StageLabel,StageLabel.Text);CancelWorkButton.Enabled=false;if(compact){CancelWorkButton.Visible=false;compactLayout.ColumnStyles[4].Width=0;}Bar.Style=ProgressBarStyle.Continuous;Bar.Value=0;return;}
            StageLabel.Text=selected.Name+" — "+selected.Stage+" ("+(int)selected.ElapsedSeconds+"s)";
            Bar.Style=selected.Percent<0&&(selected.State=="Queued"||selected.State=="Running")?ProgressBarStyle.Marquee:ProgressBarStyle.Continuous;
            Bar.Value=Math.Max(0,selected.Percent);CancelWorkButton.Enabled=selected.CanCancel;
            Details.Text=selected.Message.Length>0?selected.Message:(selected.Percent>=0?selected.Percent+"% of the current stage complete.":"Working; the total for this stage is not known.");
            if(selected.IsTerminal()) Details.Text=selected.State+": "+Details.Text;
            if(notice.Length>0)Details.Text=notice+Environment.NewLine+Details.Text;
            if(compact){
                string detail=notice.Length>0?Details.Text:selected.Message;
                StageLabel.Text=selected.Name+" — "+selected.Stage+" · "+(int)selected.ElapsedSeconds+"s"+(selected.Percent>=0?" · "+selected.Percent+"%":"")+(detail.Length>0?" · "+detail.Replace(Environment.NewLine," "):"");
                StageLabel.ForeColor=selected.State=="Failed"||notice.Length>0?Color.Tomato:ForeColor;
                CancelWorkButton.Visible=selected.CanCancel;compactLayout.ColumnStyles[4].Width=selected.CanCancel?60:0;
                tips.SetToolTip(StageLabel,selected.Name+Environment.NewLine+StageLabel.Text);tips.SetToolTip(Selector,selected.Name+" — "+selected.State);
            }
        }
        protected override void Dispose(bool disposing){if(disposing){timer.Stop();timer.Dispose();if(desktopList!=null)desktopList.Dispose();tips.Dispose();if(statusOwner!=null)statusOwner.SizeChanged-=ResizeStatusHost;if(stats!=null)stats.TextChanged-=ResizeStatusHost;if(footerPlayers!=null)footerPlayers.TextChanged-=ResizeStatusHost;if(footerBot!=null)footerBot.TextChanged-=ResizeStatusHost;Details.Dispose();Selector.Dispose();footerStatsText.Dispose();}base.Dispose(disposing);}
    }
    internal static class OperationSnapshotExtensions {
        internal static bool IsTerminal(this OperationSnapshot s){return s.State!="Running"&&s.State!="Queued";}
    }
}
