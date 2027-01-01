# Produces human-readable reports from one captured session. Never runs ECC actions.
param(
    [string]$LogDirectory = (Join-Path (Split-Path -Parent $PSScriptRoot) 'Logs\Diagnostics'),
    [string]$Session,
    [string]$OutputDirectory
)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\EccUpdateBackup.ps1"
$readerRoot=Split-Path -Parent $PSScriptRoot
Assert-EccToolRoot $readerRoot
if($OutputDirectory){
    if($OutputDirectory -notmatch ('\A'+[regex]::Escape($readerRoot)+'\\(?:Logs|Exports)\\Diagnostics\\[^\\]+\z')){
        throw 'Choose a report folder under ECC Logs\Diagnostics or Exports\Diagnostics.'
    }
    Assert-EccBackupPath $OutputDirectory
}
$operatorTraceFile=Join-Path $PSScriptRoot OperatorTrace.ps1
$operatorAction='Prepare the diagnostic report'
$operatorClock=$null
$operatorFailure=$null
$reportLease=$null
function Publish-EccReaderSummary([string]$Path,[string]$Content){
    $stage=Join-Path (Split-Path -Parent $PSScriptRoot) 'Requirements\Temp'
    Assert-EccBackupPath $Path
    Assert-EccBackupPath $stage
    [void][IO.Directory]::CreateDirectory($stage)
    $temp=Join-Path $stage ('report-'+[guid]::NewGuid().ToString('N')+'.tmp')
    $stream=[IO.File]::Open($temp,'CreateNew','Write','None')
    try{
        try{
            $bytes=[Text.UTF8Encoding]::new($false).GetBytes($Content)
            $stream.Write($bytes,0,$bytes.Length)
            $stream.Flush($true)
        }finally{$stream.Dispose()}
        if([IO.File]::Exists($Path)){
            [IO.File]::Replace($temp,$Path,[System.Management.Automation.Language.NullString]::Value)
        }else{[IO.File]::Move($temp,$Path)}
    }finally{
        if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}
    }
}
if(Test-Path -LiteralPath $operatorTraceFile){
    . $operatorTraceFile
    $operatorClock=Start-EccOperatorLog $operatorAction
}
try {
if(!$LogDirectory.Equals("$readerRoot\Logs\Diagnostics",[StringComparison]::OrdinalIgnoreCase) -and
    !$LogDirectory.StartsWith("$readerRoot\Logs\Diagnostics\",[StringComparison]::OrdinalIgnoreCase)){throw 'Select a recording inside ECC Logs\Diagnostics.'}
Assert-EccBackupPath $LogDirectory
$files=@(Get-ChildItem -LiteralPath $LogDirectory -File -Filter 'ecc-diagnostics-*.jsonl' | Sort-Object LastWriteTime -Descending)
if (-not $files.Count) { throw "No diagnostic captures in $LogDirectory" }
if (-not $Session) { $Session=$files[0].BaseName -replace '-\d{3}$','' }
$files=@($files | Where-Object {($_.BaseName -replace '-\d{3}$','') -eq $Session} | Sort-Object Name)
if (-not $files.Count) { throw "Session not found: $Session" }
foreach($capture in $files){Assert-EccBackupPath $capture.FullName}
if($Session -match '[\\/:*?"<>|]'){throw 'Invalid diagnostic session name.'}
if (-not $OutputDirectory) { $OutputDirectory=Join-Path (Split-Path -Parent $PSScriptRoot) ('Logs\Diagnostics\'+$Session+'-report') }
Assert-EccBackupPath $OutputDirectory
Assert-EccBackupPath "$readerRoot\Requirements\Temp"
[void][IO.Directory]::CreateDirectory($OutputDirectory)
$hasFiles=$false
foreach($file in [IO.DirectoryInfo]::new($OutputDirectory).EnumerateFileSystemInfos()){
    $hasFiles=$true
    Assert-EccBackupPath $file.FullName
    if($file.Attributes -band [IO.FileAttributes]::Directory){throw 'Choose a dedicated report directory.'}
}
# Label the directory before any CSV write, including interrupted reports.
$privateNotice='PRIVATE diagnostic report. Original fields may contain sensitive text. Use Save sanitized summary in Settings for shareable counts.'
$noticeFile=Join-Path $OutputDirectory 'PRIVATE-REPORT.txt'
if($hasFiles -and (![IO.File]::Exists($noticeFile) -or ([IO.FileInfo]$noticeFile).Length -gt 1024 -or
    [IO.File]::ReadAllText($noticeFile) -cne $privateNotice)){throw 'Choose an empty directory or a previous ECC report.'}
if(![IO.File]::Exists($noticeFile)){
    $notice=[IO.File]::Open($noticeFile,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
    try{$noticeBytes=[Text.Encoding]::UTF8.GetBytes($privateNotice);$notice.Write($noticeBytes,0,$noticeBytes.Length)}finally{$notice.Dispose()}
}
# Share the privacy label with readers, but allow only one report writer at
# a time. A failed or interrupted refresh can leave CSVs from two sessions.
$reportLease=[IO.File]::Open($noticeFile,'Open','ReadWrite','Read')
$summaryFile=Join-Path $OutputDirectory 'summary.txt'
$starts=@{};$ends=@{};$modal=@{};$profiles=@{}
$samples=[Collections.Generic.List[object]]::new()
$issues=[Collections.Generic.List[object]]::new()
$results=[Collections.Generic.List[object]]::new()
$delivery=[Collections.Generic.List[object]]::new()
$renderPasses=[Collections.Generic.List[object]]::new();$renderBatches=[Collections.Generic.List[object]]::new()
$renderItems=[Collections.Generic.List[object]]::new()
$deferredItems=[Collections.Generic.List[object]]::new()
$renderBoundaries=[Collections.Generic.List[object]]::new()
$renderCleanup=[Collections.Generic.List[object]]::new()
$renderFinalization=[Collections.Generic.List[object]]::new()
$managed=[Collections.Generic.List[object]]::new()
$managedUi=[Collections.Generic.List[object]]::new()
$gaps=[Collections.Generic.List[object]]::new()
$nativeLimit=4096
$nativeSlow=[Collections.Generic.List[object]]::new()
$nativeOverflow=0
$detailLimit=4096
$detailActions=[Collections.Generic.List[object]]::new()
$detailRefreshes=[Collections.Generic.List[object]]::new()
$detailOmitted=0
$refreshOmitted=0
$episodeLimit=4096
$graphEpisodes=[Collections.Generic.List[object]]::new()
$episodesOmitted=0
$retention=[Collections.Generic.List[object]]::new()
$snapshotHealth=[Collections.Generic.List[object]]::new()
$fontRecords=[Collections.Generic.List[object]]::new()
$sensorRecords=[Collections.Generic.List[object]]::new()
$cycleRecords=[Collections.Generic.List[object]]::new()
$playerRecords=[Collections.Generic.List[object]]::new()
$consumerRecords=[Collections.Generic.List[object]]::new()
$parserRecords=[Collections.Generic.List[object]]::new()
$parserOmitted=0
$captureHealth=[Collections.Generic.List[object]]::new()
$uiThreads=[Collections.Generic.List[object]]::new()
$readyAt=$null;$firstActionAt=$null;$sessionStart=$null;$badLines=0;$finished=$false
# A receipt is authoritative only at the physical end of one contiguous capture.
$captureId=$Session -replace '^ecc-diagnostics-',''
$captureSegment=0;$limitSegment=0;$captureIntact=$true;$receipt=$null;$observedDrops=0L
foreach($file in $files) {
    $captureSegment++
    if(!$file.Length -or $file.BaseName -cne ('ecc-diagnostics-{0}-{1:000}' -f $captureId,$captureSegment)){$captureIntact=$false}
    # WriteLine terminates every record, including the receipt. A complete
    # JSON object alone can survive a short write that lost the line ending.
    if($captureIntact){
        $stream=[IO.File]::Open($file.FullName,'Open','Read','ReadWrite')
        try{
            [void]$stream.Seek(-1,'End')
            if($stream.ReadByte() -ne 10){$captureIntact=$false}
        }finally{$stream.Dispose()}
    }
    foreach($batch in (Get-Content -LiteralPath $file.FullName -ReadCount 256)) {
        foreach($line in $batch) {
            if($receipt){$captureIntact=$false}
            try { $entry=$line|ConvertFrom-Json } catch { $badLines++;continue }
            if($entry.event -isnot [string] -or !$entry.event -or $line -notmatch '^\s*\{'){$badLines++;continue}
            if($entry.session -isnot [string] -or $entry.session -cne $captureId){$captureIntact=$false}
            if(($finished -and $entry.event -cnotin 'capture_limit','session_terminal') -or
               ($limitSegment -and $entry.event -cne 'session_terminal')){$captureIntact=$false}
            if($entry.event -eq 'capture_limit'){$limitSegment=$captureSegment}
            if(($null -eq $sessionStart) -ne ($entry.event -ceq 'session_start')){$captureIntact=$false}
            if($entry.event -in 'sample','session_end' -and $null -ne $entry.droppedDiagnosticEvents){
                $drops=$entry.droppedDiagnosticEvents
                if(($drops -isnot [long] -and $drops -isnot [int]) -or $drops -lt 0){$captureIntact=$false}
                elseif($drops -gt $observedDrops){$observedDrops=$drops}
            }
            switch($entry.event) {
                'session_start' {$sessionStart=$entry}
                'session_end' {$finished=$true}
                'session_terminal' {$receipt=$entry;$captureHealth.Add($entry)}
                'ui_ready' {if(-not $readyAt){$readyAt=[datetime]::Parse($entry.atUtc).ToUniversalTime()};if($null -ne $entry.uiThreadId){$uiThreads.Add($entry.uiThreadId)}}
                'span_start' {
                    $starts[$entry.id]=$entry
                    if($readyAt -and -not $firstActionAt -and $entry.name -match '^(Click|DoubleClick|callback:).*:Button') {
                        $firstActionAt=[datetime]::Parse($entry.atUtc).ToUniversalTime()
                    }
                }
                'span_end' {$ends[$entry.id]=$entry}
                'modal_timing' {$modal[$entry.id]=$entry}
                'profile_context' {if($entry.id){$profiles[$entry.id]=$entry.profile}}
                'sample' {$samples.Add($entry)}
                'operation_result' {$results.Add($entry)}
                'ui_log_delivery' {$delivery.Add($entry)}
                'ui_render_pass' {$renderPasses.Add($entry)}
                'ui_render_batch' {$renderBatches.Add($entry)}
                'ui_render_item' {$renderItems.Add($entry)}
                'ui_render_deferred_item' {$deferredItems.Add($entry)}
                'ui_render_boundary' {$renderBoundaries.Add($entry)}
                'ui_render_cleanup' {$renderCleanup.Add($entry)}
                'ui_render_finalization' {$renderFinalization.Add($entry)}
                'ui_native_slow' {if($nativeSlow.Count -lt $nativeLimit){$nativeSlow.Add($entry)}else{$nativeOverflow++}}
                {$_ -eq 'overall_graph_refresh' -or ($_ -eq 'scoped_display_refresh' -and $entry.surface -is [string] -and $entry.surface -ceq 'profile_graph')} {
                    if($graphEpisodes.Count -lt $episodeLimit){$graphEpisodes.Add($entry)}else{$episodesOmitted++}
                }
                {$_ -in 'graph_detail_start','graph_detail'} {
                    if($detailActions.Count -lt $detailLimit){$detailActions.Add($entry)}else{$detailOmitted++}
                }
                'graph_consumer' {
                    if($entry.operation -is [string] -and $entry.operation -ceq 'refresh' -and $entry.detailActionId -is [string] -and $entry.detailActionId -match '\A[0-9a-f]{32}\z'){
                        if($detailRefreshes.Count -lt $detailLimit){$detailRefreshes.Add($entry)}else{$refreshOmitted++}
                    }
                }
                'managed_operation' {$managed.Add($entry)}
                'managed_operation_ui' {$managedUi.Add($entry)}
                'memory_retention' {
                    $retention.Add($entry);$fontRecords.Add($entry)
                    if($null -ne $entry.hardwareSensors -or $entry.hardwareSensorSnapshotStatus){$sensorRecords.Add($entry)}
                }
                {$_ -in 'sensor_ownership','metrics_provider_cleanup'} {$sensorRecords.Add($entry)}
                'font_release_health' {$fontRecords.Add($entry)}
                'metrics_cycle_health' {$cycleRecords.Add($entry)}
                'player_observation' {$playerRecords.Add($entry)}
                'dashboard_consumer' {$consumerRecords.Add($entry)}
                'marker' {
                    if($entry.name -is [string] -and $entry.name.StartsWith('parser-worker-episode ',[StringComparison]::Ordinal)){
                        if($parserRecords.Count -lt $episodeLimit -and $entry.name.Length -le 1024){$parserRecords.Add($entry)}else{$parserOmitted++}
                    }
                }
                {$_ -in 'memory_ui_snapshot_health','memory_ui_snapshot_error','memory_retention_error'} {$snapshotHealth.Add($entry)}
                {$_ -in @('exception','log_signal','ui_stall_detected','ui_stall_recovered','ui_gap','sample_error','capture_limit')} {$issues.Add($entry)}
            }
            if($entry.event -eq 'ui_gap'){$gaps.Add($entry)}
            if($entry.event -in @('session_start','session_end','retention_policy','capture_limit','sample_error','memory_retention_error','memory_ui_snapshot_error')){$captureHealth.Add($entry)}
        }
    }
}
$rows=@(foreach($id in $ends.Keys) {
    $entry=$ends[$id];$firstPaint=$null;$includesDialog=$false
    if($modal.ContainsKey($id)) {$firstPaint=$modal[$id].firstWindowPaintMs;$includesDialog=$true}
    [pscustomobject]@{Id=$id;ParentId=$entry.parentId;Action=$entry.name;Profile=$profiles[$id];Source=$entry.location;ElapsedMs=$entry.elapsedMs;
        FirstWindowPaintMs=$firstPaint;IncludesDialogInteraction=$includesDialog;Outcome=$entry.outcome;EndedUtc=$entry.atUtc}
})
if([IO.File]::Exists($summaryFile)){
    Publish-EccReaderSummary $summaryFile ($privateNotice+[Environment]::NewLine+'INCOMPLETE. Report refresh started. The CSVs may be from different runs. Wait for completion. If the reader stopped, close any open CSVs and rerun ReadDiagnostics.ps1 before using this report.')
}
$rows|Sort-Object ElapsedMs -Descending|Export-Csv -LiteralPath (Join-Path $OutputDirectory 'operations.csv') -NoTypeInformation -Encoding UTF8
$unfinishedRows=@(foreach($id in $starts.Keys){if(-not $ends.ContainsKey($id)){$entry=$starts[$id];[pscustomobject]@{Id=$id;ParentId=$entry.parentId;Action=$entry.name;Source=$entry.location;StartedUtc=$entry.atUtc;Status='No completion captured'}}})
$unfinishedRows|Export-Csv -LiteralPath (Join-Path $OutputDirectory 'unfinished-operations.csv') -NoTypeInformation -Encoding UTF8
$results|Select-Object atUtc,id,outcome,resultType|Export-Csv -LiteralPath (Join-Path $OutputDirectory 'results.csv') -NoTypeInformation -Encoding UTF8
$issues|Select-Object atUtc,event,id,parentId,activeUiSpan,errorType,source,level,gapMs,heartbeatAgeMs|
    Export-Csv -LiteralPath (Join-Path $OutputDirectory 'issues.csv') -NoTypeInformation -Encoding UTF8
$samples|Select-Object atUtc,intervalMs,eccCpuPercent,eccCpuMs,wholePcCpuPercent,privateBytes,workingSetBytes,managedHeapBytes,handles,threadCount,uiHeartbeatAgeMs,maxUiGapMs,activeUiSpan,profiles,runningServers,logQueue,gameLogQueue,discordOutbox,webhookQueue,activeInstrumentedWorkers,diagnosticQueue,droppedDiagnosticEvents|
    Export-Csv -LiteralPath (Join-Path $OutputDirectory 'samples.csv') -NoTypeInformation -Encoding UTF8
@(foreach($sample in $samples){foreach($thread in $sample.threads){[pscustomobject]@{AtUtc=$sample.atUtc;Id=$thread.id;CpuMs=$thread.cpuMs;OneCorePercent=$thread.oneCorePercent;IsUi=$thread.isUi;IsRecorder=$thread.isRecorder;State=$thread.state;WaitReason=$thread.waitReason}}})|
    Export-Csv -LiteralPath (Join-Path $OutputDirectory 'threads.csv') -NoTypeInformation -Encoding UTF8
$baselineSeconds=0;$baseline=@()
if($readyAt -and $samples.Count) {
    $end=$readyAt.AddSeconds(60)
    if($firstActionAt -and $firstActionAt -lt $end){$end=$firstActionAt}
    $lastSample=[datetime]::Parse($samples[$samples.Count-1].atUtc).ToUniversalTime()
    if($lastSample -lt $end){$end=$lastSample}
    $baselineSeconds=[Math]::Max(0,($end-$readyAt).TotalSeconds)
    $baseline=@($samples|Where-Object {$at=[datetime]::Parse($_.atUtc).ToUniversalTime();$at.AddMilliseconds(-[double]$_.intervalMs) -ge $readyAt -and $at -le $end})
}
$cpuSummary=if($baseline.Count){$baseline|Measure-Object eccCpuPercent -Minimum -Maximum -Average}else{$null}
# New reports project fixed metadata only. Missing/invalid numeric values stay unknown.
$script:invalidReportValues=0;$skippedManaged=0
function Read-ReportNumber($value,[switch]$Count,[switch]$Signed){
    if($null -eq $value){return $null}
    if($value -isnot [ValueType] -or $value -is [bool]){$script:invalidReportValues++;return $null}
    try{$number=[double]$value}catch{$script:invalidReportValues++;return $null}
    if([double]::IsNaN($number) -or [double]::IsInfinity($number) -or (!$Signed -and $number -lt 0) -or ($Count -and [math]::Floor($number) -ne $number)){$script:invalidReportValues++;return $null}
    return $number
}
function Read-ReportTime($value){
    if($null -eq $value){return $null}
    if($value -is [datetimeoffset]){return $value.UtcDateTime.ToString('o')}
    if($value -is [datetime]){return $value.ToUniversalTime().ToString('o')}
    $parsed=[datetimeoffset]::MinValue
    if([string]$value -notmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$' -or -not [datetimeoffset]::TryParse([string]$value,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$parsed)){$script:invalidReportValues++;return $null}
    return $parsed.UtcDateTime.ToString('o')
}
function Read-ReportBoolean($value){
    if($null -eq $value){return $null}
    if($value -is [bool]){return $value}
    $script:invalidReportValues++;return $null
}
function Write-ReportCsv([object[]]$Rows,[string[]]$Columns,[string]$Name){
    $path=Join-Path $OutputDirectory $Name
    if($Rows.Count){$Rows|Select-Object -Property $Columns|Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8}
    else{[IO.File]::WriteAllText($path,('"'+($Columns -join '","')+'"'+"`r`n"),[Text.UTF8Encoding]::new($true))}
}
# Only fixed categories, validated parent IDs and numeric/boolean render metadata.
function Read-RenderKind($value){if($value -in @('dashboard','profiles-list','profile-fields','launch-headers','launch-section','other')){return $value};return 'unknown'}
function Read-RenderParent($value){$parsed=[uint64]0;if([string]$value -match '^\d+$' -and [uint64]::TryParse([string]$value,[ref]$parsed) -and $parsed -gt 0){return [string]$parsed};return $null}
# Numeric joins only: detailed span timing/clock guards remain in ui-spans.csv.
$renderItemRows=@(foreach($entry in $renderItems){
    $id=Read-RenderParent $entry.spanId
    [pscustomobject]@{AtUtc=(Read-ReportTime $entry.atUtc);BatchId=(Read-RenderParent $entry.batchId);ItemIndex=(Read-ReportNumber $entry.index -Count);SpanId=$id;DashboardSpanCaptured=($null -ne $id -and $starts.ContainsKey($id) -and $starts[$id].name -eq 'ui:dashboard-card')}
})
Write-ReportCsv -Rows $renderItemRows -Columns @('AtUtc','BatchId','ItemIndex','SpanId','DashboardSpanCaptured') -Name ui-render-items.csv
# Item windows are contained in the render pass. Project the original
# admission ID only. A timer span or adjacent row cannot supply a missing ID.
function Read-RenderToken($value,[string[]]$allowed){
    if($value -is [string] -and [array]::IndexOf($allowed,$value) -ge 0){return $value}
    return 'unknown'
}
$deferredKinds='profiles-list','profile-fields','launch-headers','launch-section'
$renderPhases='dispatch','build','bind','attach','layout','finalize'
$renderTerminals='Completed','Failed','Cancelled'
$deferredRows=@(foreach($entry in $deferredItems){
    $elapsed=Read-ReportNumber $entry.elapsedMs
    $valid=$null -ne $elapsed -and $entry.timingScope -is [string] -and $entry.timingScope -ceq 'inside_render'
    $times=@{};$sum=0.0
    foreach($phase in $renderPhases){
        $duration=Read-ReportNumber $entry.phaseMs.$phase
        if($null -eq $duration){$valid=$false}
        else{$times[$phase]=$duration;$sum+=$duration}
    }
    # Six intervals and one elapsed value are independently rounded to 0.001 ms.
    if(!$valid -or [math]::Abs($sum-$elapsed) -gt 0.004){$valid=$false;$times.Clear()}
    [pscustomobject]@{
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        EndedAtUtc=Read-ReportTime $entry.endedAtUtc
        BatchId=Read-RenderParent $entry.batchId
        Kind=Read-RenderToken $entry.kind $deferredKinds
        ParentId=Read-RenderParent $entry.parentId
        ItemIndex=Read-ReportNumber $entry.index -Count
        ThreadId=Read-RenderParent $entry.callingManagedThreadId
        Outcome=Read-RenderToken $entry.outcome $renderTerminals
        LastPhase=Read-RenderToken $entry.phase $renderPhases
        ElapsedMs=$elapsed
        DispatchMs=$times.dispatch
        BuildMs=$times.build
        BindMs=$times.bind
        AttachMs=$times.attach
        LayoutMs=$times.layout
        FinalizeMs=$times.finalize
        PhaseAccountingValid=$valid
    }
})
Write-ReportCsv -Rows $deferredRows -Columns @('StartedAtUtc','EndedAtUtc','BatchId','Kind','ParentId','ItemIndex','ThreadId','Outcome','LastPhase','ElapsedMs','DispatchMs','BuildMs','BindMs','AttachMs','LayoutMs','FinalizeMs','PhaseAccountingValid') -Name ui-render-deferred-items.csv
# Keep boundary records separate. Pass totals are cumulative snapshots and
# finish can precede layout when a callback cancels its own batch.
$transitions='requested','admitted','started','blocked','refused','setup_failed','finish_observed','pass_observed'
$boundaryOutcomes=$renderTerminals+@('requested','admitted','started','host_disposed','application_closing','cleanup_pending','layout_cleanup_pending','failed','pass_failed','pass_recovered','pass_returned')
$boundaryRows=@(foreach($entry in $renderBoundaries){
    [pscustomobject]@{
        RequestedAtUtc=Read-ReportTime $entry.requestedAtUtc
        ObservedAtUtc=Read-ReportTime $entry.observedAtUtc
        BatchId=Read-RenderParent $entry.batchId
        Kind=Read-RenderToken $entry.kind ($deferredKinds+@('dashboard','other'))
        ParentId=Read-RenderParent $entry.parentId
        Transition=Read-RenderToken $entry.transition $transitions
        Outcome=Read-RenderToken $entry.outcome $boundaryOutcomes
        FinishOutcome=Read-RenderToken $entry.finishOutcome $renderTerminals
        SetupMs=Read-ReportNumber $entry.setupMs
        FirstTimerWaitMs=Read-ReportNumber $entry.firstTimerWaitMs
        PassCount=Read-ReportNumber $entry.passCount -Count
        PassElapsedMs=Read-ReportNumber $entry.passElapsedMs
        RenderAndProgressMs=Read-ReportNumber $entry.renderAndProgressMs
        LayoutCallMs=Read-ReportNumber $entry.layoutCallMs
        OtherPassMs=Read-ReportNumber $entry.otherPassMs
        FinishHandlerMs=Read-ReportNumber $entry.finishHandlerMs
        CompletionCallbackMs=Read-ReportNumber $entry.completionCallbackMs
        PassActive=Read-ReportBoolean $entry.passActive
    }
})
Write-ReportCsv -Rows $boundaryRows -Columns @('RequestedAtUtc','ObservedAtUtc','BatchId','Kind','ParentId','Transition','Outcome','FinishOutcome','SetupMs','FirstTimerWaitMs','PassCount','PassElapsedMs','RenderAndProgressMs','LayoutCallMs','OtherPassMs','FinishHandlerMs','CompletionCallbackMs','PassActive') -Name ui-render-boundaries.csv
# Keep attempt snapshots and final pass observations distinct. A callback
# may cancel its own batch inside a nested render or layout window.
$releaseKinds=$deferredKinds+@('dashboard','other')
$ownerOutcomes=$renderTerminals+@('Running')
$releaseErrors='none','cancelled','access_denied','io','invalid_operation','other'
$releaseStages='stop','tick','timer','host','progress','scope','borrowed','registry'
$releaseTransitions='started','finished'
$releaseOutcomes='attempting','retained','cleanup_returned','failure_strip_retained'
$registryOutcomes='removed','retained','replaced','absent','failed'
$finalPhases='none','suspend','render','progress','layout_release','layout_guard','cleanup_guard','cleanup_release','completion_callback','finish'
function Read-ReleaseId($value){
    # Arrays and fractional values must not become apparently valid joins.
    if($value -is [string] -or $value -is [int] -or $value -is [long]){return Read-RenderParent $value}
    return $null
}
function Read-ReleaseMap($value){
    if($value -is [Management.Automation.PSCustomObject]){return $value}
    return $null
}
function Read-ReleaseDuration($value,$total){
    $ms=Read-ReportNumber $value
    if($null -ne $ms -and $null -ne $total -and $ms -gt ($total+0.001)){
        $script:invalidReportValues++
        return $null
    }
    return $ms
}
$cleanupResources=[Collections.Generic.List[object]]::new()
$cleanupRows=@(foreach($entry in $renderCleanup){
    $batchId=Read-ReleaseId $entry.batchId
    $parentId=Read-ReleaseId $entry.parentId
    $kind=Read-RenderToken $entry.kind $releaseKinds
    $attempt=Read-ReportNumber $entry.attempt -Count
    $transition=Read-RenderToken $entry.transition $releaseTransitions
    $finished=$transition -ceq 'finished'
    $elapsed=if($finished){Read-ReportNumber $entry.elapsedMs}
    $phases=Read-ReleaseMap $entry.phaseMs
    $returned=Read-ReleaseMap $entry.returned
    $counts=Read-ReleaseMap $entry.attemptCounts
    $errorsByStage=Read-ReleaseMap $entry.historicalFailureTypes
    $times=@{};$sum=0.0;$valid=$finished -and $null -ne $elapsed
    foreach($stage in ($releaseStages+@('callback','state','observer'))){
        if(!$finished -or $null -eq $phases.$stage){continue}
        $duration=Read-ReleaseDuration $phases.$stage $elapsed
        if($null -eq $duration){$valid=$false;continue}
        $times[$stage]=$duration
        $sum+=$duration
    }
    # Resource flags and attempt counts are cumulative. Do not synthesize
    # a new successful call on a retry where the resource was skipped.
    if($finished){
        foreach($stage in $releaseStages){
            if($null -eq $returned.$stage -and $null -eq $counts.$stage -and !$times.ContainsKey($stage) -and
               ($null -eq $errorsByStage.$stage -or $errorsByStage.$stage -ceq 'none')){continue}
            $cleanupResources.Add([pscustomobject]@{
                BatchId=$batchId
                Kind=$kind
                ParentId=$parentId
                Attempt=$attempt
                Resource=$stage
                CumulativeAttempts=Read-ReportNumber $counts.$stage -Count
                ReturnedToDate=Read-ReportBoolean $returned.$stage
                HistoricalFailure=Read-RenderToken $errorsByStage.$stage $releaseErrors
                ThisAttemptMs=$times[$stage]
            })
        }
    }
    $timingScope=Read-RenderToken $entry.timingScope @('inside_cleanup_attempt')
    $observerScope=Read-RenderToken $entry.observerScope @('cleanup_started_and_terminal_calls')
    $overlap=Read-RenderToken $entry.overlap @('may_overlap_render_layout_or_finish')
    # Only project a reported residual with matching timing semantics.
    # Allow independent 0.001 ms rounding of eleven phases, total and residual.
    $residual=Read-ReleaseDuration $entry.residualMs $elapsed
    if(!$valid -or $timingScope -eq 'unknown' -or $observerScope -eq 'unknown' -or $overlap -eq 'unknown' -or
       !$times.ContainsKey('observer') -or !$times.ContainsKey('state') -or $null -eq $residual -or
       [math]::Abs($sum+$residual-$elapsed) -gt 0.007){$residual=$null}
    [pscustomobject]@{
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        EndedAtUtc=$(if($finished){Read-ReportTime $entry.endedAtUtc})
        BatchId=$batchId
        Kind=$kind
        ParentId=$parentId
        ThreadId=Read-ReleaseId $entry.callingManagedThreadId
        Attempt=$attempt
        Transition=$transition
        Outcome=Read-RenderToken $entry.outcome $releaseOutcomes
        RequestedOutcome=Read-RenderToken $entry.requestedOutcome $renderTerminals
        OwnerOutcome=Read-RenderToken $entry.ownerOutcome $ownerOutcomes
        OriginalFailure=Read-RenderToken $entry.originalFailureType $releaseErrors
        Pending=Read-ReportBoolean $entry.pending
        LayoutPending=Read-ReportBoolean $entry.layoutPending
        ProgressRequired=Read-ReportBoolean $entry.progressRequired
        TimerReleasedByScope=Read-ReportBoolean $entry.timerReleasedByScope
        ProgressPreviouslyDisposed=Read-ReportBoolean $entry.progressPreviouslyDisposed
        CallbackAttempted=Read-ReportBoolean $entry.callbackAttempted
        CallbackReturned=Read-ReportBoolean $entry.callbackReturned
        RegistryOutcome=Read-RenderToken $entry.registryOutcome $registryOutcomes
        TerminalRecorded=Read-ReportBoolean $entry.terminalRecorded
        CallbacksRetained=Read-ReportBoolean $entry.callbacksRetained
        ElapsedMs=$elapsed
        CallbackMs=$times.callback
        RegistryMs=$times.registry
        StateMs=$times.state
        ObserverMs=$times.observer
        ResidualMs=$residual
        TimingScope=$timingScope
        ObserverScope=$observerScope
        Overlap=$overlap
    }
})
$cleanupColumns='StartedAtUtc','EndedAtUtc','BatchId','Kind','ParentId','ThreadId','Attempt','Transition','Outcome','RequestedOutcome','OwnerOutcome','OriginalFailure','Pending','LayoutPending','ProgressRequired','TimerReleasedByScope','ProgressPreviouslyDisposed','CallbackAttempted','CallbackReturned','RegistryOutcome','TerminalRecorded','CallbacksRetained','ElapsedMs','CallbackMs','RegistryMs','StateMs','ObserverMs','ResidualMs','TimingScope','ObserverScope','Overlap'
Write-ReportCsv -Rows $cleanupRows -Columns $cleanupColumns -Name ui-render-cleanup.csv
Write-ReportCsv -Rows $cleanupResources.ToArray() -Columns @('BatchId','Kind','ParentId','Attempt','Resource','CumulativeAttempts','ReturnedToDate','HistoricalFailure','ThisAttemptMs') -Name ui-render-cleanup-resources.csv
$finalRows=@(foreach($entry in $renderFinalization){
    $phases=Read-ReleaseMap $entry.phaseMs
    $flags=Read-ReleaseMap $entry.flags
    $elapsed=Read-ReportNumber $phases.ElapsedMs
    [pscustomobject]@{
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        EndedAtUtc=Read-ReportTime $entry.endedAtUtc
        BatchId=Read-ReleaseId $entry.batchId
        Kind=Read-RenderToken $entry.kind $releaseKinds
        ParentId=Read-ReleaseId $entry.parentId
        ThreadId=Read-ReleaseId $entry.callingManagedThreadId
        Outcome=Read-RenderToken $entry.outcome $ownerOutcomes
        Phase=Read-RenderToken $entry.phase $finalPhases
        PrimaryFailure=Read-RenderToken $entry.primaryFailureType $releaseErrors
        LayoutFailure=Read-RenderToken $entry.layoutFailureType $releaseErrors
        FinishFailure=Read-RenderToken $entry.finishFailureType $releaseErrors
        LayoutAttempted=Read-ReportBoolean $flags.LayoutAttempted
        LayoutReturned=Read-ReportBoolean $flags.LayoutReturned
        LayoutPending=Read-ReportBoolean $flags.LayoutPending
        FinishReturned=Read-ReportBoolean $flags.FinishReturned
        Finished=Read-ReportBoolean $flags.Finished
        CallbacksRetained=Read-ReportBoolean $flags.CallbacksRetained
        RetainedEntries=Read-ReportNumber $entry.retainedEntries -Count
        ElapsedMs=$elapsed
        RenderMs=Read-ReleaseDuration $phases.RenderMs $elapsed
        LayoutMs=Read-ReleaseDuration $phases.LayoutMs $elapsed
        FinishMs=Read-ReleaseDuration $phases.FinishMs $elapsed
    }
})
$finalColumns='StartedAtUtc','EndedAtUtc','BatchId','Kind','ParentId','ThreadId','Outcome','Phase','PrimaryFailure','LayoutFailure','FinishFailure','LayoutAttempted','LayoutReturned','LayoutPending','FinishReturned','Finished','CallbacksRetained','RetainedEntries','ElapsedMs','RenderMs','LayoutMs','FinishMs'
Write-ReportCsv -Rows $finalRows -Columns $finalColumns -Name ui-render-finalization.csv
$renderRows=@(foreach($entry in $renderPasses){
    $observerTail=Read-ReportNumber $entry.observerTailMs
    $elapsed=Read-ReportNumber $entry.elapsedMs;$render=Read-ReportNumber $entry.renderMs;$layout=Read-ReportNumber $entry.layoutMs;$other=Read-ReportNumber $entry.otherMs
    $valid=$null -ne $elapsed -and $null -ne $render -and $null -ne $layout -and $null -ne $other -and [math]::Abs($elapsed-$render-$layout-$other) -le 0.01
    [pscustomobject]@{AtUtc=(Read-ReportTime $entry.atUtc);BatchId=(Read-RenderParent $entry.batchId);Kind=(Read-RenderKind $entry.kind);ParentId=(Read-RenderParent $entry.parentId);ElapsedMs=$elapsed;RenderMs=$(if($valid){$render});LayoutMs=$(if($valid){$layout});OtherMs=$(if($valid){$other});PhaseAccountingValid=$valid;CompletedEntries=(Read-ReportNumber $entry.completedEntries -Count);RemainingEntries=(Read-ReportNumber $entry.remainingEntries -Count);Failed=(Read-ReportBoolean $entry.failed);ObserverTailMs=$(if($valid -and $null -ne $observerTail -and $observerTail -le ($other+0.002)){$observerTail})}
})
Write-ReportCsv -Rows $renderRows -Columns @('AtUtc','BatchId','Kind','ParentId','ElapsedMs','RenderMs','LayoutMs','OtherMs','PhaseAccountingValid','CompletedEntries','RemainingEntries','Failed','ObserverTailMs') -Name ui-render-passes.csv
$renderBatchRows=@(foreach($entry in $renderBatches){
    [pscustomobject]@{AtUtc=(Read-ReportTime $entry.atUtc);BatchId=(Read-RenderParent $entry.batchId);Kind=(Read-RenderKind $entry.kind);ParentId=(Read-RenderParent $entry.parentId);Outcome=$(if($entry.outcome -in @('Completed','Failed','Cancelled')){$entry.outcome}else{'unknown'});ElapsedMs=(Read-ReportNumber $entry.elapsedMs);TotalEntries=(Read-ReportNumber $entry.totalEntries -Count);CompletedEntries=(Read-ReportNumber $entry.completedEntries -Count);RetainedEntries=(Read-ReportNumber $entry.retainedEntries -Count);CallbacksRetained=(Read-ReportBoolean $entry.callbacksRetained)}
})
Write-ReportCsv -Rows $renderBatchRows -Columns @('AtUtc','BatchId','Kind','ParentId','Outcome','ElapsedMs','TotalEntries','CompletedEntries','RetainedEntries','CallbacksRetained') -Name ui-render-batches.csv
$phaseFields=@('parserUiMs','shutdownMs','programJournalMs','programDisplayMs','gameIngressMs','gameDisplayMs','otherMs')
$deliveryRows=@(foreach($entry in $delivery){
    $row=[ordered]@{AtUtc=(Read-ReportTime $entry.atUtc);ElapsedMs=(Read-ReportNumber $entry.elapsedMs);Failed=(Read-ReportBoolean $entry.failed);PhaseMeasured=(Read-ReportBoolean $entry.phaseMeasured)}
    foreach($field in @('programEntries','gameEntries','shutdownEntries','pendingProgram','pendingGame')){$row[$field]=Read-ReportNumber $entry.$field -Count}
    # Earlier records lack phase fields; explicit false also means unmeasured.
    foreach($field in $phaseFields){$row[$field]=if($row.PhaseMeasured -eq $true){Read-ReportNumber $entry.$field}else{$null}}
    $row.FailedPhase=if($row.PhaseMeasured -eq $true -and $row.Failed -eq $true -and $entry.failedPhase -in @('other','parserUi','shutdown','programJournal','programDisplay','gameIngress','gameDisplay')){$entry.failedPhase}else{$null}
    $phaseSum=0;$complete=$row.PhaseMeasured -eq $true
    foreach($field in $phaseFields){if($null -eq $row[$field]){$complete=$false}else{$phaseSum+=$row[$field]}}
    $row.PhaseAccountingValid=if($complete -and $null -ne $row.ElapsedMs){[math]::Abs($phaseSum-$row.ElapsedMs) -lt 0.05}else{$null}
    [pscustomobject]$row
})
Write-ReportCsv -Rows $deliveryRows -Columns (@('AtUtc','ElapsedMs','Failed','PhaseMeasured','programEntries','gameEntries','shutdownEntries','pendingProgram','pendingGame')+$phaseFields+@('FailedPhase','PhaseAccountingValid')) -Name log-delivery.csv
# Project fixed diagnostic fields only. A callback result describes its
# managed calls, separately from the worker and any subsequent release retry.
function Read-OperationErrorType($value){
    if($null -eq $value -or $value -is [string] -and !$value){return $null}
    if($value -is [string] -and $value -cin 'System.IO.IOException','System.InvalidOperationException','System.ObjectDisposedException','System.UnauthorizedAccessException','System.OperationCanceledException','System.Management.Automation.RuntimeException','System.Management.Automation.MethodInvocationException','System.Management.Automation.CmdletInvocationException'){return $value}
    return 'other'
}
$managedUiRows=@(foreach($entry in $managedUi){
    $operation=[guid]::Empty
    if(-not [guid]::TryParseExact([string]$entry.operationId,'N',[ref]$operation) -or
       $entry.workerState -isnot [string] -or $entry.workerState -cnotin 'Succeeded','Failed','Cancelled','Completed' -or
       $entry.outcome -isnot [string] -or $entry.outcome -cnotin 'callback_returned','apply_failed','discard_returned','discard_failed','owner_closed','no_apply_callback'){
        $skippedManaged++;continue
    }
    [pscustomobject]@{
        AtUtc=Read-ReportTime $entry.atUtc
        OperationId=$operation.ToString('N')
        ParentActionId=Read-RenderParent $entry.parentId
        WorkerState=$entry.workerState
        Outcome=$entry.outcome
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        ElapsedMs=Read-ReportNumber $entry.elapsedMs
        ErrorType=Read-OperationErrorType $entry.errorType
    }
})
Write-ReportCsv -Rows $managedUiRows -Columns @('AtUtc','OperationId','ParentActionId','WorkerState','Outcome','StartedAtUtc','ElapsedMs','ErrorType') -Name managed-operation-ui.csv
$managedRows=@(foreach($entry in $managed){
    $operation=[guid]::Empty
    if(-not [guid]::TryParseExact([string]$entry.operationId,'N',[ref]$operation) -or $entry.state -notin @('Queued','Succeeded','Failed','Cancelled','Completed')){$skippedManaged++;continue}
    $parent=$null;$parentValid=$true
    if(-not [string]::IsNullOrEmpty([string]$entry.parentId)){
        $number=0L
        if([long]::TryParse([string]$entry.parentId,[ref]$number) -and $number -gt 0){$parent=$number.ToString([Globalization.CultureInfo]::InvariantCulture)}else{$parentValid=$false;$script:invalidReportValues++}
    }
    # Older captures have no cleanup field. Absence cannot establish release.
    $pending=if($entry.pipelineReleasePending -is [bool]){$entry.pipelineReleasePending}else{$null}
    [pscustomobject]@{AtUtc=(Read-ReportTime $entry.atUtc);OperationId=$operation.ToString('N');ParentActionId=$parent;ParentMetadataValid=$parentValid;State=$entry.state;PipelineReleasePending=$pending;PipelineCleanupErrorType=$(if($pending){Read-OperationErrorType $entry.pipelineCleanupErrorType})}
})
Write-ReportCsv -Rows $managedRows -Columns @('AtUtc','OperationId','ParentActionId','ParentMetadataValid','State','PipelineReleasePending','PipelineCleanupErrorType') -Name managed-operation-events.csv
$managedSummary=@(foreach($group in @($managedRows|Group-Object OperationId)){
    $admissions=@($group.Group|Where-Object State -eq Queued)
    $terminal=@($group.Group|Where-Object State -ne Queued)
    $states=@($terminal.State|Where-Object {$_}|Sort-Object -Unique)
    $parents=@($group.Group.ParentActionId|Where-Object {$_}|Sort-Object -Unique)
    $parent=if($parents.Count -eq 1){$parents[0]}else{$null}
    $link=if($parents.Count -gt 1){'Conflicting parents'}elseif(@($group.Group|Where-Object {-not $_.ParentMetadataValid}).Count){'Invalid parent metadata'}elseif(-not $parent){'No parent recorded'}elseif($starts.ContainsKey($parent) -or $ends.ContainsKey($parent)){'Parent span captured'}else{'Parent span not captured'}
    $admitted=@($admissions.AtUtc|Where-Object {$_}|Sort-Object|Select-Object -First 1)
    $ended=@($terminal.AtUtc|Where-Object {$_}|Sort-Object|Select-Object -Last 1)
    $interval=$null
    $intervalStatus=if($states.Count -gt 1){'Conflicting terminal states'}elseif($terminal.Count -gt 1){'Repeated terminal state'}elseif(-not $admitted.Count){'No admission timestamp captured'}elseif(-not $ended.Count){'No terminal timestamp captured'}else{
        $delta=([datetimeoffset]$ended[0]-[datetimeoffset]$admitted[0]).TotalMilliseconds
        if($delta -ge 0){$interval=[math]::Round($delta,3);'Observed publication interval'}else{'Timestamp order uncertain'}
    }
    [pscustomobject]@{OperationId=$group.Name;ParentActionId=$parent;ParentLink=$link;AdmissionCaptured=($admissions.Count -gt 0);FirstAdmissionUtc=$(if($admitted.Count){$admitted[0]}else{$null});LastTerminalUtc=$(if($ended.Count){$ended[0]}else{$null});TerminalStates=($states -join ';');TerminalCount=$terminal.Count;Status=$(if($states.Count -gt 1){'Conflicting terminal states'}elseif($terminal.Count -gt 1){'Repeated terminal state'}elseif($states.Count -eq 1){'Terminal state captured'}else{'No terminal state captured'});ObservedPublicationIntervalMs=$interval;PublicationIntervalStatus=$intervalStatus;EventCount=$group.Count}
})
Write-ReportCsv -Rows $managedSummary -Columns @('OperationId','ParentActionId','ParentLink','AdmissionCaptured','FirstAdmissionUtc','LastTerminalUtc','TerminalStates','Status','ObservedPublicationIntervalMs','PublicationIntervalStatus','EventCount','TerminalCount') -Name managed-operations.csv
function Read-GraphId($value){
    if($value -is [string] -and $value -match '\A[0-9a-f]{32}\z'){return $value.ToLowerInvariant()}
}
$detailErrors='none','disposed','cancelled','access_denied','io','invalid_operation','other'
# Preserve observed transitions in capture order. Recording may start or stop
# mid-episode, so a missing boundary must never imply success or failure.
$episodeRows=@(foreach($entry in $graphEpisodes){
    $overall=$entry.event -eq 'overall_graph_refresh'
    $scope=if($overall){'overall_graph'}else{'profile_graph'}
    $phases=if($overall){'rebind','history','tooltip','complete'}else{'history'}
    [pscustomobject]@{
        Surface=$scope
        OwnerId=$(if(!$overall){Read-GraphId $entry.ownerId})
        EpisodeId=Read-GraphId $entry.episodeId
        ParentId=Read-ReleaseId $entry.parentId
        Transition=Read-RenderToken $entry.transition @('failed','summary','recovered')
        Phase=Read-RenderToken $entry.phase $phases
        LastFailureType=Read-RenderToken $entry.lastFailureType $detailErrors
        EpisodeStartedAtUtc=Read-ReportTime $entry.episodeStartedAtUtc
        EpisodeElapsedMs=Read-ReportNumber $entry.episodeElapsedMs
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        EndedAtUtc=Read-ReportTime $entry.endedAtUtc
        ExecutionMs=Read-ReportNumber $entry.executionMs
        Requested=Read-ReportNumber $(if($overall){$entry.requestedGraphs}else{$entry.requestedItems}) -Count
        HistoryAttempted=Read-ReportNumber $(if($overall){$entry.historyAttempted}else{$entry.attemptedItems}) -Count
        HistoryReturned=Read-ReportNumber $(if($overall){$entry.historyReturned}else{$entry.returnedItems}) -Count
        TooltipsReturned=$(if($overall){Read-ReportNumber $entry.tooltipsReturned -Count})
        FailedPasses=Read-ReportNumber $entry.failedPasses -Count
        FailureEpisodes=Read-ReportNumber $entry.failureEpisodes -Count
        Recoveries=Read-ReportNumber $entry.recoveries -Count
        ChangedErrors=Read-ReportNumber $entry.changedErrors -Count
    }
})
Write-ReportCsv -Rows $episodeRows -Columns @('Surface','OwnerId','EpisodeId','ParentId','Transition','Phase','LastFailureType','EpisodeStartedAtUtc','EpisodeElapsedMs','StartedAtUtc','EndedAtUtc','ExecutionMs','Requested','HistoryAttempted','HistoryReturned','TooltipsReturned','FailedPasses','FailureEpisodes','Recoveries','ChangedErrors') -Name graph-refresh-episodes.csv
$detailStages='preparation','allocation','initial_refresh','history_refresh','workspace_route','timer_start','cleanup'
# Preserve individual records. A timer result can stand alone and an interrupted
# open can have only a start. Do not infer a pairing from timestamps or owner.
$actionRows=@(foreach($entry in $detailActions){
    $startOnly=$entry.event -eq 'graph_detail_start'
    $times=Read-ReleaseMap $entry.phaseMs
    $retained=Read-ReleaseMap $entry.graphRetention
    [pscustomobject]@{
        Record=if($startOnly){'start'}else{'result'}
        OwnerId=Read-GraphId $entry.ownerId
        ActionId=Read-GraphId $entry.actionId
        ParentId=Read-ReleaseId $entry.parentId
        Operation=Read-RenderToken $entry.operation @('open','reuse','initial_refresh','timer_refresh','cleanup')
        Outcome=Read-RenderToken $entry.outcome @('started','returned','refused','failed','retained','released','timer_released','recovered','slow')
        Phase=Read-RenderToken $entry.phase $detailStages
        StartedAtUtc=Read-ReportTime $entry.startedAtUtc
        EndedAtUtc=$(if(!$startOnly){Read-ReportTime $entry.endedAtUtc})
        ExecutionMs=$(if(!$startOnly){Read-ReportNumber $entry.executionMs})
        PreparationMs=Read-ReportNumber $times.preparation
        AllocationMs=Read-ReportNumber $times.allocation
        InitialRefreshMs=Read-ReportNumber $times.initial_refresh
        HistoryRefreshMs=Read-ReportNumber $times.history_refresh
        WorkspaceRouteMs=Read-ReportNumber $times.workspace_route
        TimerStartMs=Read-ReportNumber $times.timer_start
        CleanupMs=Read-ReportNumber $times.cleanup
        OriginalError=Read-RenderToken $entry.originalError $detailErrors
        CleanupError=Read-RenderToken $entry.cleanupError $detailErrors
        FormDisposed=Read-ReportBoolean $entry.formDisposed
        TimerDisposeReturned=Read-ReportBoolean $entry.timerDisposeReturned
        TimerReleasePending=Read-ReportBoolean $retained.timerReleasePending
        GraphOwnerId=Read-GraphId $retained.ownerId
        DetailFormReferences=Read-ReportNumber $retained.detailFormReferences -Count
        CleanupCallbacks=Read-ReportNumber $retained.cleanupCallbacks -Count
        TimersAcquired=Read-ReportNumber $retained.timersAcquired -Count
        TimerDisposalsReturned=Read-ReportNumber $retained.timerDisposeReturned -Count
        CleanupFailures=Read-ReportNumber $retained.cleanupFailures -Count
        WindowReferences=Read-ReportNumber $retained.windowReferences -Count
        ObservationReferences=Read-ReportNumber $retained.observationReferences -Count
        BucketReferences=Read-ReportNumber $retained.bucketReferences -Count
        FailedRefreshes=Read-ReportNumber $entry.failedRefreshes -Count
        RefreshRecoveries=Read-ReportNumber $entry.refreshRecoveries -Count
    }
})
Write-ReportCsv -Rows $actionRows -Columns @('Record','OwnerId','ActionId','ParentId','Operation','Outcome','Phase','StartedAtUtc','EndedAtUtc','ExecutionMs','PreparationMs','AllocationMs','InitialRefreshMs','HistoryRefreshMs','WorkspaceRouteMs','TimerStartMs','CleanupMs','OriginalError','CleanupError','FormDisposed','TimerDisposeReturned','TimerReleasePending','FailedRefreshes','RefreshRecoveries','GraphOwnerId','DetailFormReferences','CleanupCallbacks','TimersAcquired','TimerDisposalsReturned','CleanupFailures','WindowReferences','ObservationReferences','BucketReferences') -Name graph-detail.csv
$refreshRows=@(foreach($entry in $detailRefreshes){
    [pscustomobject]@{
        DetailActionId=Read-GraphId $entry.detailActionId
        ConsumerId=Read-GraphId $entry.ownerId
        OperationId=Read-GraphId $entry.operationId
        Outcome=Read-RenderToken $entry.outcome @('returned','failed','skipped_disposed')
        Phase=Read-RenderToken $entry.phase @('query','projection','layout','invalidation','returned','disposed')
        ErrorType=Read-RenderToken $entry.errorType $detailErrors
        ExecutionMs=Read-ReportNumber $entry.executionMs
        QueryMs=Read-ReportNumber $entry.queryMs
        ProjectionMs=Read-ReportNumber $entry.projectionMs
        LayoutMs=Read-ReportNumber $entry.layoutMs
        InvalidationMs=Read-ReportNumber $entry.invalidationMs
        QueriesAttempted=Read-ReportNumber $entry.queriesAttempted -Count
        QueriesReturned=Read-ReportNumber $entry.queriesReturned -Count
    }
})
Write-ReportCsv -Rows $refreshRows -Columns @('DetailActionId','ConsumerId','OperationId','Outcome','Phase','ErrorType','ExecutionMs','QueryMs','ProjectionMs','LayoutMs','InvalidationMs','QueriesAttempted','QueriesReturned') -Name graph-detail-refresh.csv
# Legacy records have message numbers but no phase. Derive a fixed label
# from the message only. Never export arbitrary control names or captions.
$nativeTypes=@('DesktopForm','Form','EccMetricLabel','EccMetricsPanel','SlowPauseFixture','PerformanceGraph','BufferedLogBox','ToolWorkspace','RetainedToolTabs','OperationView','ThemeNumericUpDown','ThemeProgressBar','DisabledCaption','LogCleanupPreviewList','Panel','TableLayoutPanel','FlowLayoutPanel','SplitContainer','SplitterPanel','UserControl','TabControl','TabPage','Button','Label','ListView','ListBox','TextBox','RichTextBox','ComboBox','DataGridView','CheckBox','PictureBox','GroupBox','ProgressBar','NumericUpDown','TreeView')
$nativeMessages=@{'5'='WM_SIZE';'15'='WM_PAINT';'20'='WM_ERASEBKGND';'71'='WM_WINDOWPOSCHANGED';'133'='WM_NCPAINT';'791'='WM_PRINT';'792'='WM_PRINTCLIENT'}
function Read-NativeMessage($value){
    if($value -is [int] -or $value -is [long]){
        $key=[string]$value
        if($nativeMessages.ContainsKey($key)){
            $phase=if($value -in 5,71){'layout'}elseif($value -in 791,792){'print'}else{'paint'}
            return @{Id=$value;Name=$nativeMessages[$key];Phase=$phase}
        }
    }
    return @{Id=$null;Name='unknown';Phase='unknown'}
}
$slowRows=@(foreach($entry in $nativeSlow){
    $msg=Read-NativeMessage $entry.message
    $depth=Read-ReportNumber $entry.dispatchDepth -Count
    if($depth -eq 0){$depth=$null}
    $startTick=Read-ReleaseId $entry.startedQpc
    $endTick=Read-ReleaseId $entry.endedQpc
    if($startTick -and $endTick -and [uint64]$startTick -gt [uint64]$endTick){$startTick=$endTick=$null;$script:invalidReportValues++}
    [pscustomobject]@{
        AtUtc=(Read-ReportTime $entry.atUtc);ParentId=(Read-ReleaseId $entry.parentId)
        ControlType=(Read-RenderToken $entry.controlType $nativeTypes);Message=$msg.Id;MessageName=$msg.Name;Phase=$msg.Phase
        ElapsedMs=(Read-ReportNumber $entry.elapsedMs);DispatchDepth=$depth;DispatchReturned=(Read-ReportBoolean $entry.dispatchReturned)
        StartedQpc=$startTick;EndedQpc=$endTick;SuppressedSinceLast=(Read-ReportNumber $entry.suppressedSinceLast -Count)
    }
})
Write-ReportCsv -Rows $slowRows -Columns @('AtUtc','ParentId','ControlType','Message','MessageName','Phase','ElapsedMs','DispatchDepth','DispatchReturned','StartedQpc','EndedQpc','SuppressedSinceLast') -Name ui-native-slow.csv
$nativeGapRows=[Collections.Generic.List[object]]::new()
$nativeGapOverflow=0
$gapNumber=0
$gapRows=@(foreach($entry in $gaps){
    $gapNumber++
    $hasWork=$entry.completedUiWork -is [array]
    if($hasWork){
        foreach($item in $entry.completedUiWork){
            if($item.name -isnot [string] -or $item.name -cnotmatch '\Anative:([A-Za-z0-9_]{1,64}):([0-9]{1,5})\z'){continue}
            if($nativeGapRows.Count -ge $nativeLimit){$nativeGapOverflow++;continue}
            $controlType=Read-RenderToken $Matches[1] $nativeTypes
            $msg=Read-NativeMessage ([int]$Matches[2])
            $nativeGapRows.Add([pscustomobject]@{
                GapRecord=$gapNumber;ControlType=$controlType;Message=$msg.Id;MessageName=$msg.Name
                Phase=$msg.Phase;ElapsedMs=(Read-ReportNumber $item.elapsedMs);EndedQpc=(Read-ReleaseId $item.endedQpc)
            })
        }
    }
    if($null -ne $entry.completedUiWork -and -not $hasWork){$script:invalidReportValues++}
    $work=@($entry.completedUiWork|Where-Object name -eq 'ui:log-delivery')
    $total=$null
    if($hasWork){$total=0;foreach($item in $work){$duration=Read-ReportNumber $item.elapsedMs;if($null -eq $duration){$total=$null;break};$total+=$duration}}
    [pscustomobject]@{AtUtc=(Read-ReportTime $entry.atUtc);GapMs=(Read-ReportNumber $entry.gapMs);WindowVisible=(Read-ReportBoolean $entry.windowVisible);WindowOpacity=(Read-ReportNumber $entry.windowOpacity);WindowState=$(if($entry.windowState -in @('Normal','Minimized','Maximized')){$entry.windowState}else{$null});CompletedDeliveryPasses=$(if($hasWork){$work.Count}else{$null});CompletedDeliveryRecordedMs=$total}
})
Write-ReportCsv -Rows $gapRows -Columns @('AtUtc','GapMs','WindowVisible','WindowOpacity','WindowState','CompletedDeliveryPasses','CompletedDeliveryRecordedMs') -Name ui-gaps.csv
Write-ReportCsv -Rows $nativeGapRows.ToArray() -Columns @('GapRecord','ControlType','Message','MessageName','Phase','ElapsedMs','EndedQpc') -Name ui-gap-native.csv
# Retention owners publish numeric snapshots only; absent/busy owners stay unknown.
$ownerStatuses='available','partial','absent','busy','failed','invalid','unsupported','unbound','ambiguous','wrong_thread','reentrant','not_published','unavailable','unknown'
$snapshotReasons='none','not_published','shared_busy','font_busy','font_failed','font_invalid','font_unsupported','render_invalid','workspace_ambiguous','workspace_wrong_thread','workspace_failed','workspace_unsupported','workspace_invalid','ui_work_busy','snapshot_failed'
$snapshotErrors='none','io','access_denied','disposed','cancelled','invalid_operation','other'
$uiStatusFields='fontSnapshotStatus','fontReleaseSnapshotStatus','renderSnapshotStatus','workspaceSnapshotStatus','uiWorkSnapshotStatus'
$workerStatusFields='sharedSnapshotStatus','historySnapshotStatus','historyRetentionSnapshotStatus','operationsSnapshotStatus','nativeCounterSnapshotStatus','hardwareSensorSnapshotStatus'
$snapshotColumns=@('BackgroundCaptureMs','UiSnapshotCaptureMs','UiSnapshotStatus','UiSnapshotReason','UiSnapshotError','CaptureStartedAtUtc','CaptureEndedAtUtc','UiSnapshotStartedAtUtc','UiSnapshotEndedAtUtc','FontSnapshotError','WorkspaceSnapshotError','HistorySnapshotError','OperationsSnapshotError')+$uiStatusFields+$workerStatusFields
$memoryFields=@('assemblies','virtualBytes','privateBytes','workingSetBytes','managedHeapBytes','gen2Collections','gdiObjects','userObjects','gameParserQueue','logTailReaders','logTailCachedProfiles','logTailBufferedChars','logTailBacklogBytes')
$uiFields=@('renderBatches','renderRetainedEntries','renderRemainingEntries','renderCallbacks','fontRegistered','fontReferences','fontRetired','fontRetiredReferences','openForms','hookedControls','guiRegisteredResources','popupScopes','operationCallbacks','operationBatches','operationReported','operationStages','recentUiWork')
$historyFields=@('timelines','samples','capacityPerTimeline','timelineLimit','retentionSeconds')
$operationFields=@('active','pending','history','resources','debugPending')
$memoryRows=@(foreach($entry in $retention){
    $row=[ordered]@{AtUtc=(Read-ReportTime $entry.atUtc);UiSnapshotAgeMs=(Read-ReportNumber $entry.uiSnapshotAgeMs);CaptureMs=(Read-ReportNumber $entry.captureMs)}
    foreach($field in $memoryFields){$row[$field]=Read-ReportNumber $entry.$field -Count}
    foreach($field in $uiFields){$row['ui_'+$field]=Read-ReportNumber $entry.ui.$field -Count}
    foreach($field in $historyFields){$row['history_'+$field]=Read-ReportNumber $entry.history.$field -Count:($field -ne 'retentionSeconds')}
    foreach($field in $operationFields){$row['operations_'+$field]=Read-ReportNumber $entry.operations.$field -Count}
    # Legacy frames stored the reason and error only on the UI object. Fall
    # back only on absent keys, so explicit null and measured zero stay distinct.
    $uiFrame=Read-ReleaseMap $entry.ui
    $keys=$entry.PSObject.Properties.Name
    $row.BackgroundCaptureMs=if($keys -contains 'backgroundCaptureMs'){Read-ReportNumber $entry.backgroundCaptureMs}else{$row.CaptureMs}
    $row.UiSnapshotCaptureMs=if($keys -contains 'uiSnapshotCaptureMs'){Read-ReportNumber $entry.uiSnapshotCaptureMs}else{Read-ReportNumber $uiFrame.snapshotCaptureMs}
    $row.UiSnapshotStatus=if($keys -contains 'uiSnapshotStatus'){Read-RenderToken $entry.uiSnapshotStatus $ownerStatuses}else{Read-RenderToken $uiFrame.snapshotStatus $ownerStatuses}
    $row.UiSnapshotReason=if($keys -contains 'uiSnapshotReason'){Read-RenderToken $entry.uiSnapshotReason $snapshotReasons}else{Read-RenderToken $uiFrame.snapshotReason $snapshotReasons}
    $row.UiSnapshotError=if($keys -contains 'uiSnapshotError'){Read-RenderToken $entry.uiSnapshotError $snapshotErrors}else{Read-RenderToken $uiFrame.snapshotError $snapshotErrors}
    $row.CaptureStartedAtUtc=Read-ReportTime $entry.captureStartedAtUtc
    $row.CaptureEndedAtUtc=Read-ReportTime $entry.captureEndedAtUtc
    $row.UiSnapshotStartedAtUtc=Read-ReportTime $uiFrame.snapshotStartedAtUtc
    $row.UiSnapshotEndedAtUtc=Read-ReportTime $uiFrame.snapshotEndedAtUtc
    $row.FontSnapshotError=Read-RenderToken $uiFrame.fontSnapshotError $snapshotErrors
    $row.WorkspaceSnapshotError=Read-RenderToken $uiFrame.workspaceSnapshotError $snapshotErrors
    $row.HistorySnapshotError=Read-RenderToken $entry.historySnapshotError $snapshotErrors
    $row.OperationsSnapshotError=Read-RenderToken $entry.operationsSnapshotError $snapshotErrors
    $row.SharedSnapshotError=Read-RenderToken $entry.sharedSnapshotError $snapshotErrors
    foreach($field in $uiStatusFields){$row[$field]=Read-RenderToken $uiFrame.$field $ownerStatuses}
    foreach($field in $workerStatusFields){$row[$field]=Read-RenderToken $entry.$field $ownerStatuses}
    [pscustomobject]$row
})
$memoryColumns=@('AtUtc','UiSnapshotAgeMs','CaptureMs')+$memoryFields+@($uiFields|ForEach-Object {'ui_'+$_})+@($historyFields|ForEach-Object {'history_'+$_})+@($operationFields|ForEach-Object {'operations_'+$_})
Write-ReportCsv -Rows $memoryRows -Columns ($memoryColumns+$snapshotColumns+'SharedSnapshotError') -Name memory-retention.csv
$snapshotRows=@(foreach($entry in $snapshotHealth){
    $background=$entry.event -eq 'memory_retention_error'
    [pscustomobject]@{
        AtUtc=Read-ReportTime $entry.atUtc
        Event=Read-RenderToken $entry.event @('memory_ui_snapshot_health','memory_ui_snapshot_error','memory_retention_error')
        Transition=Read-RenderToken $entry.transition @('limited','summary','slow','recovered')
        Status=Read-RenderToken $entry.status $ownerStatuses
        Reason=Read-RenderToken $entry.reason $snapshotReasons
        ErrorType=Read-RenderToken $entry.errorType $snapshotErrors
        LastLimitedReason=Read-RenderToken $entry.lastLimitedReason $snapshotReasons
        UiSnapshotCaptureMs=$(if(!$background){Read-ReportNumber $entry.uiSnapshotCaptureMs})
        BackgroundCaptureMs=$(if($background){Read-ReportNumber $entry.backgroundCaptureMs})
        LimitedPasses=Read-ReportNumber $entry.limitedPasses -Count
        FailedPasses=Read-ReportNumber $entry.failedPasses -Count
        EpisodeElapsedMs=Read-ReportNumber $entry.episodeElapsedMs
        ParentId=Read-ReleaseId $entry.parentId
    }
})
Write-ReportCsv -Rows $snapshotRows -Columns @('AtUtc','Event','Transition','Status','Reason','ErrorType','LastLimitedReason','UiSnapshotCaptureMs','BackgroundCaptureMs','LimitedPasses','FailedPasses','EpisodeElapsedMs','ParentId') -Name memory-snapshot-health.csv
# Samples and notices can describe the same revision. Only the intersection
# count can distinguish a failed unused font from one with a live binding.
$fontColumns='AtUtc','Record','Transition','SnapshotStatus','UiSnapshotAgeMs','Revision','Attempts','Failures','Retries','Returned','Recovered','RemovedOwners','UnconfirmedRemovals','FailedRetained','ZeroReferenceRetired','FailedZeroReference','FailedWithReferences','ZeroReferenceWithoutFailure','OldestFailedAgeMs','LastDurationMs','LastOrigin','LastFailureKind','LastFailedAtUtc','LastRecoveredAtUtc'
$sensorColumns='AtUtc','Record','OwnerId','Transition','SnapshotStatus','ObservedAtUtc','LastSlot','LastOrigin','LastOutcome','ComputerReferences','LegacyReferences','AcquiredReferences','CloseAttempts','CloseFailures','CloseReturned','RemovedReferences','FailureEpisodes','Recoveries','OwnerManagedThreadId','CallingManagedThreadId','Passes','ComputerCleanupPending','LegacyCleanupPending','SensorCloseReturned','CounterCloseReturned','ComputerPendingError','LegacyPendingError','LastError','PrimaryError','CloseMs','EpisodeElapsedMs','ExecutionMs','ElapsedMs','RetryWaitAndOtherMs','NativeReleaseVerified'
$sensorErrors='none','cancelled','access_denied','io','invalid_operation','other'
$cycleColumns='AtUtc','Transition','Outcome','OuterOutcome','Stage','OverallStatus','ProfileStatus','CapacityStatus','OverallOutcome','ProfileOutcome','OverallHistoryOutcome','OverallHistoryReason','OwnerId','CycleId','OverallAttemptId','ProfileAttemptId','Admitted','CallsReturned','StopRequested','Sequence','OverallFailedProviders','OverallValidFields','OverallStaleFields','OverallBaselineFields','OverallUnavailableFields','ProfileAccepted','ProfileRefused','ProfileHistoryFailed','ProfileSkippedDeleted','ProfileSkippedChanged','ProfileUnconsidered','CapacityEntries','CapacityFailedEntries','OverallCpuLastValidAgeSeconds','OverallMemoryLastValidAgeSeconds','OverallNetworkLastValidAgeSeconds','OverallDiskLastValidAgeSeconds','OverallHardwareLastValidAgeSeconds','CadenceWaitMs','OverallMs','ProfileMs','ExecutionMs','ElapsedMs','ObservationMs'
$playerColumns='AtUtc','OwnerId','RequestId','ObservationId','Transition','Kind','Source','PollResult','Correlation','ObservedUtc','AgeSeconds','Available','Players','ObservedZero','TrustedZero','Throttled','SessionKnown','FailedVisits','ElapsedMs'
$consumerReasons='accepted','partial','disabled','shutdown','missing_frame','missing_owner','owner_mismatch','missing_record','missing_frame_time','future_frame','stale_frame','missing_record_time','future_record','stale_record','producer_error','culture_changed','profile_changed','session_changed','input_changed','expired','invalid_view','validation_failed','projection_failed','runtime_unavailable','activity_unavailable'
$consumerColumns='AtUtc','OwnerId','WorkerOwnerId','Kind','Transition','Reason','LastRefusal','Accepted','FrameAgeSeconds','RecordAgeSeconds','ValidationMs','Request','LastDequeueWaitMs','Visits','AcceptedVisits','RefusedVisits','Recoveries','SuppressedVisits','Requests','Coalesced','Dequeued','Requeued'
# Legacy markers omit phase counters. Leave absent, malformed and
# not-attempted measurements empty and never export the marker itself.
$parserCounts='Revision','Thread','Failures','EpisodeFailures','Cancellations','ReturnedAfterFailure','Evicted','AuthFailures','SemanticFailures','PartialReturns','UnverifiedReturns'
$parserTimes='ExecutionMs','AuthMs','SemanticMs'
$parserColumns=@('AtUtc','OwnerId','WorkerId','EpisodeId','Transition','Phase','Category','Notice','StartedUtc','EndedUtc')+$parserCounts+$parserTimes
$parserRows=foreach($record in $parserRecords){
    $fields=@{}
    foreach($pair in $record.name.Split(' ')){
        if($pair -cmatch '^([a-zA-Z]+)=(\S+)$'){$fields[$Matches[1]]=$Matches[2]}
    }
    $row=[ordered]@{
        AtUtc=Read-ReportTime $record.atUtc
        OwnerId=Read-GraphId $fields.owner
        WorkerId=Read-GraphId $fields.worker
        EpisodeId=Read-GraphId $fields.episode
        Transition=Read-RenderToken $fields.transition @('failed','summary','returned_after_failure')
        Phase=Read-RenderToken $fields.phase @('semantic','device_auth')
        Category=Read-RenderToken $fields.category @('none','cancelled','access_denied','io','invalid_operation','other')
        Notice=Read-RenderToken $fields.notice @('Queued','Unavailable','Unconfirmed')
        StartedUtc=Read-ReportTime $fields.startedUtc
        EndedUtc=Read-ReportTime $fields.endedUtc
    }
    foreach($key in $parserCounts){
        $number=0L
        $row[$key]=if($fields[$key] -match '^[0-9]+$' -and [long]::TryParse($fields[$key],[ref]$number)){$number}
    }
    foreach($key in $parserTimes){
        $row[$key]=if($fields[$key] -match '^[0-9]{1,16}(?:\.[0-9]{1,6})?$'){[double]$fields[$key]}
    }
    [pscustomobject]$row
}
Write-ReportCsv -Rows @($parserRows) -Columns $parserColumns -Name parser-episodes.csv
if($consumerRecords.Count){
    $consumerRecords | ForEach-Object {
        [pscustomobject]@{
            AtUtc=Read-ReportTime $_.atUtc
            OwnerId=Read-GraphId $_.ownerId
            WorkerOwnerId=Read-GraphId $_.workerOwnerId
            Kind=Read-RenderToken $_.kind @('health','timer','badge','countdown','fallback')
            Transition=Read-RenderToken $_.transition @('initial','refused','changed','summary','recovered')
            Reason=Read-RenderToken $_.reason $consumerReasons
            LastRefusal=Read-RenderToken $_.lastRefusal $consumerReasons
            Accepted=Read-ReportBoolean $_.accepted
            FrameAgeSeconds=Read-ReportNumber $_.frameAgeSeconds -Signed
            RecordAgeSeconds=Read-ReportNumber $_.recordAgeSeconds -Signed
            ValidationMs=Read-ReportNumber $_.validationMs
            Request=Read-RenderToken $_.request @('none','added','coalesced')
            LastDequeueWaitMs=Read-ReportNumber $_.lastDequeueWaitMs
            Visits=Read-ReportNumber $_.Visits -Count
            AcceptedVisits=Read-ReportNumber $_.AcceptedVisits -Count
            RefusedVisits=Read-ReportNumber $_.RefusedVisits -Count
            Recoveries=Read-ReportNumber $_.Recoveries -Count
            SuppressedVisits=Read-ReportNumber $_.SuppressedVisits -Count
            Requests=Read-ReportNumber $_.Requests -Count
            Coalesced=Read-ReportNumber $_.Coalesced -Count
            Dequeued=Read-ReportNumber $_.Dequeued -Count
            Requeued=Read-ReportNumber $_.Requeued -Count
        }
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'dashboard-consumers.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $consumerColumns -Name dashboard-consumers.csv
}

if($playerRecords.Count){
    $playerRecords | ForEach-Object {
        [pscustomobject]@{
            AtUtc=Read-ReportTime $_.atUtc
            OwnerId=Read-GraphId $_.ownerId
            RequestId=Read-GraphId $_.requestId
            ObservationId=Read-GraphId $_.observationId
            Transition=Read-RenderToken $_.transition @('initial','changed','summary','recovered')
            Kind=Read-RenderToken $_.kind @('acquired','reused','stale','unknown_age','old_session','fallback','unavailable')
            Source=Read-RenderToken $_.source @('unknown','live_log','telnet','rcon','rest','seven_log','minecraft_log','hytale_log','ProjectZomboidLog','7DaysToDieTelnet','HytaleWhoLog','MinecraftHeartbeat','PalworldRest','SatisfactoryLog','SatisfactoryApi')
            PollResult=Read-RenderToken $_.pollResult @('not_polled','pending','success','transport_failed','parse_failed','invalid_count','read_failed','missing','empty','unmatched','invalid_roster','publication_failed')
            Correlation=Read-RenderToken $_.correlation @('unknown','direct','request_window')
            ObservedUtc=Read-ReportTime $_.observedUtc
            AgeSeconds=Read-ReportNumber $_.ageSeconds
            Available=Read-ReportBoolean $_.available
            Players=Read-ReportNumber $_.count -Count
            ObservedZero=Read-ReportBoolean $_.observedZero
            TrustedZero=Read-ReportBoolean $_.trustedZero
            Throttled=Read-ReportBoolean $_.throttled
            SessionKnown=Read-ReportBoolean $_.sessionKnown
            FailedVisits=Read-ReportNumber $_.failedVisits -Count
            ElapsedMs=Read-ReportNumber $_.elapsedMs
        }
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'player-observations.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $playerColumns -Name player-observations.csv
}

if($cycleRecords.Count){
    $cycleRecords | ForEach-Object {
        [pscustomobject]@{
            AtUtc=Read-ReportTime $_.atUtc
            Transition=Read-RenderToken $_.Transition @('initial','changed','summary')
            Outcome=Read-RenderToken $_.Outcome @('completed','partial','unknown','failed','cancelled')
            OuterOutcome=Read-RenderToken $_.OuterOutcome @('returned','failed','cancelled')
            Stage=Read-RenderToken $_.Stage @('cadence','capacity','overall','profile','status','returned')
            OverallStatus=Read-RenderToken $_.OverallStatus @('available','not_started','missing','stale','wrong_owner','wrong_thread','invalid')
            ProfileStatus=Read-RenderToken $_.ProfileStatus @('available','not_started','missing','stale','wrong_owner','wrong_thread','invalid')
            CapacityStatus=Read-RenderToken $_.CapacityStatus @('available','not_published','invalid')
            OverallOutcome=Read-RenderToken $_.OverallOutcome @('completed','partial','cancelled','failed')
            ProfileOutcome=Read-RenderToken $_.ProfileOutcome @('completed','partial','cancelled','failed')
            OverallHistoryOutcome=Read-RenderToken $_.OverallHistoryOutcome @('not_attempted','accepted','refused','failed')
            OverallHistoryReason=Read-RenderToken $_.OverallHistoryReason @('accepted','expired','timeline_limit','out_of_order','invalid_input','not_attempted','unknown')
            OwnerId=Read-GraphId $_.OwnerId
            CycleId=Read-GraphId $_.CycleId
            OverallAttemptId=Read-GraphId $_.OverallAttemptId
            ProfileAttemptId=Read-GraphId $_.ProfileAttemptId
            Admitted=Read-ReportBoolean $_.Admitted
            CallsReturned=Read-ReportBoolean $_.CallsReturned
            StopRequested=Read-ReportBoolean $_.StopRequested
            Sequence=Read-ReportNumber $_.Sequence -Count
            OverallFailedProviders=Read-ReportNumber $_.OverallFailedProviders -Count
            OverallValidFields=Read-ReportNumber $_.OverallValidFields -Count
            OverallStaleFields=Read-ReportNumber $_.OverallStaleFields -Count
            OverallBaselineFields=Read-ReportNumber $_.OverallBaselineFields -Count
            OverallUnavailableFields=Read-ReportNumber $_.OverallUnavailableFields -Count
            ProfileAccepted=Read-ReportNumber $_.ProfileAccepted -Count
            ProfileRefused=Read-ReportNumber $_.ProfileRefused -Count
            ProfileHistoryFailed=Read-ReportNumber $_.ProfileHistoryFailed -Count
            ProfileSkippedDeleted=Read-ReportNumber $_.ProfileSkippedDeleted -Count
            ProfileSkippedChanged=Read-ReportNumber $_.ProfileSkippedChanged -Count
            ProfileUnconsidered=Read-ReportNumber $_.ProfileUnconsidered -Count
            CapacityEntries=Read-ReportNumber $_.CapacityEntries -Count
            CapacityFailedEntries=Read-ReportNumber $_.CapacityFailedEntries -Count
            OverallCpuLastValidAgeSeconds=Read-ReportNumber $_.OverallCpuLastValidAgeSeconds
            OverallMemoryLastValidAgeSeconds=Read-ReportNumber $_.OverallMemoryLastValidAgeSeconds
            OverallNetworkLastValidAgeSeconds=Read-ReportNumber $_.OverallNetworkLastValidAgeSeconds
            OverallDiskLastValidAgeSeconds=Read-ReportNumber $_.OverallDiskLastValidAgeSeconds
            OverallHardwareLastValidAgeSeconds=Read-ReportNumber $_.OverallHardwareLastValidAgeSeconds
            CadenceWaitMs=Read-ReportNumber $_.CadenceWaitMs
            OverallMs=Read-ReportNumber $_.OverallMs
            ProfileMs=Read-ReportNumber $_.ProfileMs
            ExecutionMs=Read-ReportNumber $_.ExecutionMs
            ElapsedMs=Read-ReportNumber $_.ElapsedMs
            ObservationMs=Read-ReportNumber $_.ObservationMs
        }
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'metrics-cycles.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $cycleColumns -Name metrics-cycles.csv
}

if($sensorRecords.Count){
    $sensorRecords | ForEach-Object {
        $sample=$_.event -eq 'memory_retention'
        $cleanup=$_.event -eq 'metrics_provider_cleanup'
        $record=if($sample){'sample'}elseif($cleanup){'provider_cleanup'}else{'wrapper'}
        $s=if($sample){Read-ReleaseMap $_.hardwareSensors}else{$_}
        [pscustomobject]@{
            AtUtc=Read-ReportTime $_.atUtc
            Record=$record
            OwnerId=Read-GraphId $s.ownerId
            Transition=$(if($cleanup){Read-RenderToken $s.transition @('started','waiting','returned')}elseif(!$sample){Read-RenderToken $s.transition @('failed','summary','recovered','removal_unconfirmed')})
            SnapshotStatus=$(if($sample){Read-RenderToken $_.hardwareSensorSnapshotStatus $ownerStatuses})
            ObservedAtUtc=Read-ReportTime $s.observedAtUtc
            LastSlot=$(if(!$cleanup){Read-RenderToken $s.lastSlot @('none','computer','legacy')})
            LastOrigin=$(if(!$cleanup){Read-RenderToken $s.lastOrigin @('none','retry','legacy_sample','no_readings','sample_failure','shutdown','module_remove')})
            LastOutcome=$(if(!$cleanup){Read-RenderToken $s.lastOutcome @('not_attempted','retained','close_returned')})
            ComputerReferences=Read-ReportNumber $s.computerReferences -Count
            LegacyReferences=Read-ReportNumber $s.legacyReferences -Count
            AcquiredReferences=Read-ReportNumber $s.acquiredReferences -Count
            CloseAttempts=Read-ReportNumber $s.closeAttempts -Count
            CloseFailures=Read-ReportNumber $s.closeFailures -Count
            CloseReturned=Read-ReportNumber $s.closeReturned -Count
            RemovedReferences=Read-ReportNumber $s.removedReferences -Count
            FailureEpisodes=Read-ReportNumber $s.failureEpisodes -Count
            Recoveries=Read-ReportNumber $s.recoveries -Count
            OwnerManagedThreadId=Read-ReportNumber $s.ownerManagedThreadId -Count
            CallingManagedThreadId=Read-ReportNumber $s.callingManagedThreadId -Count
            Passes=Read-ReportNumber $s.passes -Count
            ComputerCleanupPending=Read-ReportBoolean $s.computerCleanupPending
            LegacyCleanupPending=Read-ReportBoolean $s.legacyCleanupPending
            SensorCloseReturned=Read-ReportBoolean $s.sensorCloseReturned
            CounterCloseReturned=Read-ReportBoolean $s.counterCloseReturned
            ComputerPendingError=$(if(!$cleanup){Read-RenderToken $s.computerPendingError $sensorErrors})
            LegacyPendingError=$(if(!$cleanup){Read-RenderToken $s.legacyPendingError $sensorErrors})
            LastError=$(if(!$cleanup){Read-RenderToken $s.lastError $sensorErrors})
            PrimaryError=$(if(!$cleanup){Read-RenderToken $s.primaryError $sensorErrors})
            CloseMs=Read-ReportNumber $s.closeMs
            EpisodeElapsedMs=Read-ReportNumber $s.episodeElapsedMs
            ExecutionMs=Read-ReportNumber $s.executionMs
            ElapsedMs=Read-ReportNumber $s.elapsedMs
            RetryWaitAndOtherMs=Read-ReportNumber $s.retryWaitAndOtherMs
            NativeReleaseVerified=$false
        }
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'sensor-release.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $sensorColumns -Name sensor-release.csv
}

if($fontRecords.Count){
    $fontRecords | ForEach-Object {
        $sample=$_.event -eq 'memory_retention'
        $ui=Read-ReleaseMap $_.ui
        $health=if($sample){Read-ReleaseMap $ui.fontReleaseHealth}else{$_}
        $failed=Read-ReportNumber $health.failedRetained -Count
        $unused=Read-ReportNumber $health.zeroReferenceRetired -Count
        $both=Read-ReportNumber $health.failedZeroReference -Count
        if($null -eq $failed -or $null -eq $unused -or $both -gt $failed -or $both -gt $unused){$both=$null}
        [pscustomobject]@{
            AtUtc=Read-ReportTime $_.atUtc
            Record=if($sample){'sample'}else{'notice'}
            Transition=$(if(!$sample){Read-RenderToken $_.transition @('retained','summary','recovered','history_recovered','history_uncertain')})
            SnapshotStatus=$(if($sample){Read-RenderToken $ui.fontReleaseSnapshotStatus $ownerStatuses})
            UiSnapshotAgeMs=$(if($sample){Read-ReportNumber $_.uiSnapshotAgeMs})
            Revision=Read-ReportNumber $health.revision -Count
            Attempts=Read-ReportNumber $health.attempts -Count
            Failures=Read-ReportNumber $health.failures -Count
            Retries=Read-ReportNumber $health.retries -Count
            Returned=Read-ReportNumber $health.returned -Count
            Recovered=Read-ReportNumber $health.recovered -Count
            RemovedOwners=Read-ReportNumber $health.removedOwners -Count
            UnconfirmedRemovals=Read-ReportNumber $health.unconfirmedRemovals -Count
            FailedRetained=$failed
            ZeroReferenceRetired=$unused
            FailedZeroReference=$both
            FailedWithReferences=$(if($null -ne $both){$failed-$both})
            ZeroReferenceWithoutFailure=$(if($null -ne $both){$unused-$both})
            OldestFailedAgeMs=Read-ReportNumber $health.oldestFailedAgeMs
            LastDurationMs=Read-ReportNumber $health.lastDurationMs
            LastOrigin=Read-RenderToken $health.lastOrigin @('none','retire','owner_release','binding_release','binding_finalizer')
            LastFailureKind=Read-RenderToken $health.lastFailureKind @('none','io','access_denied','disposed','cancelled','invalid_operation','native','other')
            LastFailedAtUtc=Read-ReportTime $health.lastFailedAtUtc
            LastRecoveredAtUtc=Read-ReportTime $health.lastRecoveredAtUtc
        }
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'font-release.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $fontColumns -Name font-release.csv
}
# Project only named scalar fields. Never enumerate arbitrary cache keys or
# object contents. Keep one row per memory sample, including legacy samples.
$ownerFields=[ordered]@{
    workspace='toolForms','disposedToolFormReferences','attachedPages','profilePageReferences','detachedProfilePages','scrollEntries','scrollEntriesRemoved','pendingNavigationReferences','activePageReferences','lastToolPageReferences','navigationCallbacks','draftGuards','draftBaselineEntries','draftApprovedDiscardEntries','draftDeferredHandlers','unknownDraftGuards','admissionFailures','removedToolPages','cleanupAttempts','cleanupFailures','cleanupReturned'
    models='configEditors','configModels','configValueEntries','configMatchEntries','configRows','configRetiredControls','configPendingOperations','configOperationEntries','configOriginalChars','hytaleManagers','hytaleDraftEntries','hytaleRows','hytaleOperationReferences','hytaleRenderOperationReferences','hytaleChannelReferences','unknownConfigOwners','unknownHytaleOwners','unknownModelTags'
    profile='editorModelReferences','editorBaselineReferences','closeApprovalReferences','layoutSnapshotReferences','creationFormReferences','editorModelEntries','editorBaselineEntries','closeApprovalEntries','profileFieldEntries','layoutFieldEntries','creationOperationReferences','creationResetCallbacks','creationDraftGuards','creationBaselineEntries','creationDiscardEntries','creationDeferredHandlers','unknownFields'
    caches='dashboardCards','commandWindows','configWindows','hytaleWindows','pzAssetIndices','pzImportedImages','pzItemCatalogs','pzVehicleCatalogs','pzCatalogScanCompleteness','minecraftBundledRows','hytaleBundledRows','launchEntries','launchCatalogReferences','launchCacheReferences','launchPendingReferences','unknownFields'
    history='appendAttempts','accepted','refusedExpired','refusedTimelineLimit','rejectedOrder','expiredSamples','overwrittenSamples','expiredTimelines','createdTimelines'
    sensors='acquiredReferences','closeAttempts','closeFailures','closeReturned','removedReferences','computerReferences','legacyReferences'
    counters='queryReferences','trackedCounterEntries','counterEntryStorageCapacity','queryAcquisitions','closeAttempts','closeAcknowledged','queryReferencesRemoved','counterEntriesRemoved','closeFailures','sharedReaderReferences'
}
$ownerColumns=@('Sample','AtUtc','UiSnapshotAgeMs','WorkspaceId','ProfileId','HistoryId','SensorId','CounterId','OldestAgeAtAdvanceSeconds','CounterCleanupPending','ComputerCleanupPending','LegacyCleanupPending')
foreach($key in $ownerFields.Keys){
    $ownerColumns+=$key+'_status'
    foreach($field in $ownerFields[$key]){$ownerColumns+=$key+'_'+$field}
}
$sampleNumber=0
if($retention.Count){
    # Stream the wide table instead of retaining a second object graph per sample.
    $retention | ForEach-Object {
        $entry=$_
        $sampleNumber++
        $ui=Read-ReleaseMap $entry.ui
        $ws=Read-ReleaseMap $ui.workspace
        $profile=Read-ReleaseMap $ws.profileRetention
        $history=Read-ReleaseMap $entry.historyRetentionHealth
        $sensors=Read-ReleaseMap $entry.hardwareSensors
        $counters=Read-ReleaseMap $entry.nativeCounters
        $sources=@{workspace=$ws;models=Read-ReleaseMap $ws.modelRetention;profile=$profile;caches=Read-ReleaseMap $profile.guiCaches;history=$history;sensors=$sensors;counters=$counters}
        $states=@{workspace=$ui.workspaceSnapshotStatus;models=$ws.modelRetentionSnapshotStatus;profile=$ws.profileRetentionSnapshotStatus;caches=$profile.guiCacheSnapshotStatus;history=$entry.historySnapshotStatus;sensors=$entry.hardwareSensorSnapshotStatus;counters=$entry.nativeCounterSnapshotStatus}
        $row=[ordered]@{
            Sample=$sampleNumber
            AtUtc=Read-ReportTime $entry.atUtc
            UiSnapshotAgeMs=Read-ReportNumber $entry.uiSnapshotAgeMs
            WorkspaceId=Read-GraphId $ws.ownerId
            ProfileId=Read-GraphId $profile.ownerId
            HistoryId=Read-GraphId $history.ownerId
            SensorId=Read-GraphId $sensors.ownerId
            CounterId=Read-GraphId $counters.ownerId
            OldestAgeAtAdvanceSeconds=Read-ReportNumber $history.oldestAgeAtAdvanceSeconds
            CounterCleanupPending=Read-ReportBoolean $counters.cleanupPending
            ComputerCleanupPending=Read-ReportBoolean $sensors.computerCleanupPending
            LegacyCleanupPending=Read-ReportBoolean $sensors.legacyCleanupPending
        }
        foreach($key in $ownerFields.Keys){
            $row[$key+'_status']=Read-RenderToken $states[$key] $ownerStatuses
            foreach($field in $ownerFields[$key]){$row[$key+'_'+$field]=Read-ReportNumber $sources[$key].$field -Count}
        }
        [pscustomobject]$row
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'memory-owners.csv') -NoTypeInformation -Encoding UTF8
}else{
    Write-ReportCsv -Rows @() -Columns $ownerColumns -Name memory-owners.csv
}
$resourceCountFields=@('gen0Collections','gen1Collections','gen2Collections','handles','threadCount','profiles','runningServers','logQueue','gameLogQueue','discordOutbox','webhookQueue','activeInstrumentedWorkers','diagnosticQueue','droppedDiagnosticEvents')
$resourceNumberFields=@('intervalMs','eccCpuPercent','eccCpuMs','wholePcCpuPercent','privateBytes','workingSetBytes','managedHeapBytes','uiHeartbeatAgeMs','maxUiGapMs','collectionMs')
$resourceRows=@(foreach($entry in $samples){
    $row=[ordered]@{AtUtc=(Read-ReportTime $entry.atUtc)}
    foreach($field in $resourceCountFields){$row[$field]=Read-ReportNumber $entry.$field -Count}
    foreach($field in $resourceNumberFields){$row[$field]=Read-ReportNumber $entry.$field}
    [pscustomobject]$row
})
Write-ReportCsv -Rows $resourceRows -Columns (@('AtUtc')+$resourceCountFields+$resourceNumberFields) -Name resource-samples.csv
$gapResourceRows=@(foreach($entry in $gaps){
    $row=[ordered]@{AtUtc=(Read-ReportTime $entry.atUtc);GapMs=(Read-ReportNumber $entry.gapMs);UiCpuContextValid=(Read-ReportBoolean $entry.uiThreadCpuContextValid)}
    foreach($field in @('gen0Collections','gen1Collections','gen2Collections','messagesSincePreviousPulse')){$row[$field]=Read-ReportNumber $entry.$field -Count}
    $row.LastNonTimerMessageAgeMs=Read-ReportNumber $entry.lastNonTimerMessageAgeMs
    foreach($field in @('uiThreadKernelMs','uiThreadUserMs','uiThreadCpuIntervalMs')){$row[$field]=if($row.UiCpuContextValid -eq $true){Read-ReportNumber $entry.$field}else{$null}}
    $row.ObservedUiThreadCpuMs=if($row.UiCpuContextValid -eq $true -and $null -ne $row.uiThreadKernelMs -and $null -ne $row.uiThreadUserMs){$row.uiThreadKernelMs+$row.uiThreadUserMs}else{$null}
    [pscustomobject]$row
})
Write-ReportCsv -Rows $gapResourceRows -Columns @('AtUtc','GapMs','UiCpuContextValid','gen0Collections','gen1Collections','gen2Collections','messagesSincePreviousPulse','LastNonTimerMessageAgeMs','uiThreadKernelMs','uiThreadUserMs','uiThreadCpuIntervalMs','ObservedUiThreadCpuMs') -Name ui-gap-resources.csv
function Test-RecorderReceipt($record){
    if(!$record -or !$captureIntact -or $badLines -or !$sessionStart -or $record.event -cne 'session_terminal'){return $false}
    if($record.outcome -isnot [string] -or $record.outcome -cnotin 'drained','capture_limit' -or
       $record.stopMarker -isnot [string] -or $record.stopMarker -cnotin 'queued','queue_full','not_requested' -or
       $record.atUtc -is [array] -or !(Read-ReportTime $record.atUtc)){return $false}
    foreach($field in 'segment','queueFullDrops','oversizedDrops','budgetDrops','droppedDiagnosticEvents','remainingQueue'){
        $value=$record.$field
        if(($value -isnot [long] -and $value -isnot [int]) -or $value -lt 0){return $false}
    }
    $total=[decimal]$record.queueFullDrops+$record.oversizedDrops+$record.budgetDrops
    if($record.segment -ne $captureSegment -or $total -ne $record.droppedDiagnosticEvents -or $total -lt $observedDrops){return $false}
    if(($finished -and $record.stopMarker -ne 'queued') -or ($record.stopMarker -eq 'queue_full' -and !$record.queueFullDrops)){return $false}
    if($record.outcome -eq 'drained'){
        return !$budgetMarkers -and !$record.budgetDrops -and !$record.remainingQueue -and
            ($record.stopMarker -eq 'queue_full' -or $finished)
    }
    # The first rejected event is already off the queue. Both it and the abandoned backlog count once.
    return $budgetMarkers -eq 1 -and $limitSegment -eq $captureSegment -and
        ([decimal]$record.remainingQueue+1) -eq $record.budgetDrops
}
$budgetMarkers=@($captureHealth|Where-Object Event -eq capture_limit).Count
$receiptValid=Test-RecorderReceipt $receipt
$receiptStatus='unknown'
$finalCounts='unknown (no persisted terminal-health receipt)'
$finalCategories='outcome=unknown, stopMarker=unknown, queueFullDrops=unknown, oversizedDrops=unknown, budgetDrops=unknown'
if($receiptValid){
    $receiptStatus='valid'
    $finalCounts="droppedDiagnosticEvents=$($receipt.droppedDiagnosticEvents), remainingQueue=$($receipt.remainingQueue)"
    $finalCategories="outcome=$($receipt.outcome), stopMarker=$($receipt.stopMarker), queueFullDrops=$($receipt.queueFullDrops), oversizedDrops=$($receipt.oversizedDrops), budgetDrops=$($receipt.budgetDrops)"
}elseif($receipt){$finalCounts='unknown (invalid, stale, conflicting or incomplete terminal evidence)'}
$receiptColumns=@('segment','outcome','stopMarker','queueFullDrops','oversizedDrops','budgetDrops','remainingQueue')
$healthRows=@(foreach($entry in $captureHealth){
    $row=[ordered]@{AtUtc=(Read-ReportTime $entry.atUtc);Event=$entry.event}
    if($entry.event -eq 'session_terminal'){
        $row.ReceiptStatus=$receiptStatus
        if($receiptValid){
            foreach($field in $receiptColumns+'droppedDiagnosticEvents'){$row[$field]=$entry.$field}
        }
    }else{
        foreach($field in @('sampleIntervalMs','maxFileMB','maxSegments','budgetBytes','replacedFiles','replacedBytes','droppedDiagnosticEvents')){$row[$field]=Read-ReportNumber $entry.$field -Count}
    }
    [pscustomobject]$row
})
Write-ReportCsv -Rows $healthRows -Columns (@('AtUtc','Event','sampleIntervalMs','maxFileMB','maxSegments','budgetBytes','replacedFiles','replacedBytes','droppedDiagnosticEvents','ReceiptStatus')+$receiptColumns) -Name capture-health.csv
$captureStatus=if($budgetMarkers -and $finished){'Budget-limit and session-end markers captured'}elseif($budgetMarkers){'Recording budget-limit marker captured'}elseif($finished){'Session-end marker captured'}else{'No terminal recorder marker captured'}
if($receiptValid){$captureStatus="Recorder terminal outcome $($receipt.outcome)"}
$maxDropValues=@($resourceRows.droppedDiagnosticEvents)+@($healthRows.droppedDiagnosticEvents)
$maxDropValues=@($maxDropValues|Where-Object {$null -ne $_})
$maxDropText=if($maxDropValues.Count){[string](($maxDropValues|Measure-Object -Maximum).Maximum)}else{'unknown'}
$stopRows=@($healthRows|Where-Object Event -eq 'session_end')
$stopDropValues=@($stopRows|ForEach-Object {$_.droppedDiagnosticEvents}|Where-Object {$null -ne $_})
$stopDropText=if($stopDropValues.Count){'available snapshots '+$stopDropValues.Count+'; range '+[string](($stopDropValues|Measure-Object -Minimum).Minimum)+'–'+[string](($stopDropValues|Measure-Object -Maximum).Maximum)}else{'unknown'}
$memorySummary=@(foreach($field in @('privateBytes','managedHeapBytes','handles')){
    $valid=@($resourceRows|Where-Object {$_.AtUtc -and $null -ne $_.$field}|Sort-Object AtUtc)
    if($valid.Count){'- '+$field+': first='+$valid[0].$field+'; last='+$valid[-1].$field+'; timed observed maximum='+(($valid|Measure-Object -Property $field -Maximum).Maximum)+'; valid timed samples='+$valid.Count}else{'- '+$field+': no valid timed sampled values captured'}
})
$stageLabels=@{parserUiMs='parser UI actions';shutdownMs='shutdown stage drain';programJournalMs='Program journal admission';programDisplayMs='Program display/routing';gameIngressMs='game parser ingress';gameDisplayMs='game display/history buffering';otherMs='unclassified work'}
$slowestLines=@(foreach($record in @($deliveryRows|Where-Object {$null -ne $_.ElapsedMs}|Sort-Object ElapsedMs -Descending|Select-Object -First 5)){
    $stage='phase unavailable or inconsistent'
    if($record.PhaseAccountingValid -eq $true){$largest=@($phaseFields|Sort-Object {$record.$_} -Descending|Select-Object -First 1);$stage=$stageLabels[$largest[0]]+' '+$record.($largest[0])+' ms'}
    $at=if($record.AtUtc){$record.AtUtc}else{'timestamp unavailable'}
    $failure=if($null -eq $record.Failed){'unknown'}else{[string]$record.Failed}
    '- '+$record.ElapsedMs+' ms at '+$at+'; failed='+$failure+'; largest measured stage: '+$stage
})
if(-not $slowestLines.Count){$slowestLines=@('- No delivery durations captured.')}
Import-Module (Join-Path $PSScriptRoot DiagnosticGapContext.psm1) -Force
$gapContext=Get-EccReportGapContext -Gaps $gapRows -GapResources $gapResourceRows -Delivery $deliveryRows -Samples $resourceRows -ParentRequest $script:operatorRequest
$contextColumns=@('GapRecord','AtUtc','GapMs','WindowVisible','WindowOpacity','IntervalAvailable','EstimatedDeliveryPasses','EstimatedDeliveryUnionMs','CandidateDeliveryRecord','CandidateWholePassMs','CandidateLargestMeasuredStage','CandidateWholeStageMs','PreviousSampleRecord','PreviousSampleAtUtc','PreviousSampleAgeMs','NextSampleRecord','NextSampleAtUtc','NextSampleDelayMs','ResourceSamplesInWindow','UiCpuContextValid','ObservedUiThreadCpuMs','UiThreadCpuIntervalMs','Gen0Collections','Gen1Collections','Gen2Collections')
foreach($prefix in @('Previous_','Next_')){foreach($field in @('privateBytes','managedHeapBytes','handles','logQueue','gameLogQueue','diagnosticQueue','droppedDiagnosticEvents')){$contextColumns+=($prefix+$field)}}
Write-ReportCsv -Rows $gapContext.Rows -Columns $contextColumns -Name ui-gap-context.csv
Write-ReportCsv -Rows $gapContext.Links -Columns @('GapRecord','DeliveryRecord','DeliveryAtUtc','WholePassMs','EstimatedOverlapMs','Failed','PhaseMeasured','PhaseAccountingValid') -Name ui-gap-delivery.csv
$gapLines=@(foreach($context in @($gapContext.Rows|Where-Object IntervalAvailable|Sort-Object GapMs -Descending|Select-Object -First 5)){
    $before=if($null -eq $context.PreviousSampleAgeMs){'unavailable'}else{[string]$context.PreviousSampleAgeMs+' ms before gap start'}
    $after=if($null -eq $context.NextSampleDelayMs){'unavailable'}else{[string]$context.NextSampleDelayMs+' ms after recovery'}
    $opacity=if($null -eq $context.WindowOpacity){'unknown'}else{[string]$context.WindowOpacity}
    $visible=if($null -eq $context.WindowVisible){'unknown'}else{[string]$context.WindowVisible}
    '- Gap '+$context.GapRecord+': '+$context.GapMs+' ms at '+$context.AtUtc+'; visible='+$visible+'; opacity='+$opacity+'; estimated delivery overlap='+$context.EstimatedDeliveryUnionMs+' ms ('+$context.EstimatedDeliveryPasses+' passes); prior sample '+$before+'; next sample '+$after
})
if(-not $gapLines.Count){$gapLines=@('- No valid recovered gap intervals captured.')}
Import-Module (Join-Path $PSScriptRoot DiagnosticUiSpanContext.psm1) -Force
$uiGapInputs=@(for($i=0;$i -lt $gapRows.Count;$i++){[pscustomobject]@{AtUtc=$gapRows[$i].AtUtc;GapMs=$gapRows[$i].GapMs;ThreadId=$gaps[$i].threadId}})
$uiContext=Get-EccReportUiSpanContext -Starts $starts -Ends $ends -UiThreads $uiThreads.ToArray() -Gaps $uiGapInputs -ParentRequest $script:operatorRequest
Write-ReportCsv -Rows $uiContext.Spans -Columns @('SpanRecord','SpanId','ParentId','ThreadId','Name','Source','StartedUtc','EndedUtc','RecordedElapsedMs','TimestampWindowMs','TimingStatus','ParentLink','CapturedDirectChildren','CapturedChildUnionMs','WindowOutsideCapturedChildrenMs') -Name ui-spans.csv
Write-ReportCsv -Rows $uiContext.Links -Columns @('GapRecord','SpanRecord','SpanId','ParentId','Name','Source','EstimatedOverlapMs','WholeSpanWindowMs','WholeWindowOutsideCapturedChildrenMs') -Name ui-gap-spans.csv
Write-ReportCsv -Rows $uiContext.Gaps -Columns @('GapRecord','GapThreadId','AtUtc','GapMs','UiThreadIdentityAvailable','IntervalAvailable','CapturedUiSpanIntersections','EstimatedCapturedUiSpanUnionMs','GapWindowOutsideCapturedUiSpansMs') -Name ui-gap-span-coverage.csv
$text=@"
$privateNotice
ECC diagnostic capture: $Session
Session-end marker captured: $finished
Recorder termination evidence: $captureStatus
Captured session-end stop-request rows: $($stopRows.Count)
Available pre-admission drop snapshots on those rows: $stopDropText
Persisted terminal-health receipt: $receiptStatus
Final post-request/drain dropped-event count and pending backlog: $finalCounts
Recorder terminal categories: $finalCategories
Completed spans: $($rows.Count)
Unfinished spans: $($unfinishedRows.Count)
Completed spans without a captured start: $(@($ends.Keys|Where-Object {-not $starts.ContainsKey($_)}).Count)
Samples: $($samples.Count)
Captured $($deferredRows.Count) deferred item observations and $($boundaryRows.Count) render boundaries.
Use BatchId within this capture to link ui-render-deferred-items.csv to ui-render-boundaries.csv. A blank ParentId means the original action is unknown.
Item timings cover slow returns, failures and cancellations inside a render pass. Fast returns are normally omitted. LastPhase identifies the last stage reached.
FirstTimerWaitMs measures scheduling delay after admission. Pass totals accumulate across visits. Adding item or finish time to pass totals would double-count work. Native paint is unconfirmed.
Captured $($cleanupRows.Count) cleanup observations and $($finalRows.Count) pass finalizations.
Use BatchId and Attempt within this capture to join ui-render-cleanup.csv to ui-render-cleanup-resources.csv. A started record alone leaves completion unknown.
The resource table lists returned calls, counts and errors to date. ThisAttemptMs covers only the named attempt. Check Pending separately from LayoutPending.
A successful retry can release retained resources while the owner outcome stays failed. TerminalRecorded is a local flag. Native paint, physical release and delivery remain unconfirmed.
Use ui-render-finalization.csv to distinguish the primary failure from layout and finish failures. Cleanup may overlap render, layout or finish. Avoid adding these windows.
ObserverMs covers cleanup-start and terminal reporting calls. It excludes cleanup-end publication and later pass reports. ResidualMs is unassigned elapsed time. Blank timings mean unavailable or skipped, while zero is a measured value.
ObserverTailMs in ui-render-passes.csv measures end-of-pass and finalization reporting inside OtherMs. It excludes publication of the pass record itself.
Slow/failed delivery records: $($deliveryRows.Count)
Delivery records with measured phases: $(@($deliveryRows|Where-Object PhaseMeasured -eq $true).Count)
Delivery records with inconsistent phase accounting: $(@($deliveryRows|Where-Object PhaseAccountingValid -eq $false).Count)
Managed operation events / distinct operations: $($managedRows.Count) / $($managedSummary.Count)
Managed operations without a captured terminal state: $(@($managedSummary|Where-Object Status -eq 'No terminal state captured').Count)
Managed operations with conflicting terminal states: $(@($managedSummary|Where-Object Status -eq 'Conflicting terminal states').Count)
Managed operations with repeated identical terminals: $(@($managedSummary|Where-Object Status -eq 'Repeated terminal state').Count)
Managed UI callback observations: $($managedUiRows.Count)
Pipeline releases still pending at publication: $(@($managedRows|Where-Object PipelineReleasePending -eq $true).Count)
Recovered UI gaps: $($gapRows.Count)
Paired UI spans / unusable UI timing pairs: $($uiContext.Spans.Count) / $($uiContext.UnusableUiTimingPairs)
Span pairs with unavailable thread identity / other-thread pairs: $($uiContext.PairsWithUnknownThread) / $($uiContext.OtherThreadPairs)
Unavailable gap/delivery intervals and sample timestamps for context: $($gapContext.UnavailableGapIntervals) / $($gapContext.UnavailableDeliveryIntervals) / $($gapContext.UnavailableSampleTimes)
Memory-retention records / snapshot errors: $($memoryRows.Count) / $(@($healthRows|Where-Object Event -in @('memory_retention_error','memory_ui_snapshot_error')).Count)
Sample capture errors: $(@($healthRows|Where-Object Event -eq 'sample_error').Count)
Maximum observed dropped diagnostic events: $maxDropText
Skipped invalid managed events / invalid new metadata values: $skippedManaged / $script:invalidReportValues
Unreadable/incomplete JSON lines: $badLines
Initial quiet observation window: $([Math]::Round($baselineSeconds,1)) seconds
ECC CPU in that window min/average/max: $($cpuSummary.Minimum) / $($cpuSummary.Average) / $($cpuSummary.Maximum)

Up to five slowest captured delivery passes (threshold-selected evidence):
$($slowestLines -join [Environment]::NewLine)

Sampled resource observations (not a leak diagnosis):
$($memorySummary -join [Environment]::NewLine)

Up to five largest recovered gaps (timestamp-based context, not causation):
$($gapLines -join [Environment]::NewLine)

Interpretation:
- The initial window is a candidate baseline, not proof of idle. Check runningServers, background work and sample activity.
- ElapsedMs includes nested work and waits. Do not add parent and child durations.
- IncludesDialogInteraction means elapsed time can include time spent reading/using a window. FirstWindowPaintMs measures its first observed paint, not all data ready.
- handler_returned and completed_without_reported_result do not confirm functional success.
- reported_success/reported_failure come from ECC's result contract; verify game-side effects separately.
- No completion captured can mean work was still active, the process exited, capture was limited, or completion failed.
- Thread OneCorePercent uses one logical processor as 100%; eccCpuPercent is normalized across the host.
- Recorder thread is identified so profiling overhead is visible. Data are sampled, so brief peaks can be missed.
- log-delivery.csv contains threshold-selected slow/failed passes, not all callback time. Journal admission time does not establish a synchronous disk wait. Blank phase fields are unknown, not zero.
- ui-gaps.csv lists delivery work retained at recovery. That bounded completed-work context is not a clipped overlap calculation or proof that delivery caused the whole gap; records can be missing or dropped.
- Join managed-operation-ui.csv to managed-operation-events.csv by OperationId to compare worker state, callback or discard outcome and final state. A missing observation leaves that phase unknown. PipelineReleasePending describes only the publication instant. A later disposal retry can change ownership.
- managed-operations.csv links observed IDs to captured parent spans. Publication intervals include admission/result delivery and are not worker-only durations. Missing/conflicting evidence is explicit; a terminal state does not confirm game-side effects.
- Analysis report folders are preserved in full by automatic ECC log cleanup, including current, legacy and mixed report files. Report files are not advertised as cleanup targets; raw REC segments remain a separate previewed category.
- New tables project fixed metadata fields; this report is not a complete privacy/redaction audit of the existing capture or reports.
- graph-detail.csv contains $($actionRows.Count) detail records ($detailOmitted omitted). Match ActionId to DetailActionId in graph-detail-refresh.csv ($($refreshRows.Count) refreshes, $refreshOmitted omitted). Both tables retain the first $detailLimit eligible records. Older captures and independent sampling can leave either side missing.
- Query, projection, managed layout and invalidation occur within refresh work. Do not add nested times. A returned route or invalidation does not establish visible selection, native paint or a pause cause.
- graph-refresh-episodes.csv contains $($episodeRows.Count) observed transitions ($episodesOmitted omitted, first $episodeLimit retained). Group by Surface, OwnerId where present and EpisodeId. Failure counts are cumulative per owner. Recovery describes returned refresh calls only. Data can still be unavailable. Missing transitions do not establish recovery.
- ui-native-slow.csv contains $($slowRows.Count) slow dispatches ($nativeOverflow omitted). ui-gap-native.csv lists $($nativeGapRows.Count) completed native work entries ($nativeGapOverflow omitted) by GapRecord in ui-gap-context.csv. Each table retains the first $nativeLimit rows in capture order. Phases derive from message numbers.
- Dispatch times are inclusive. Nested dispatches and gap entries can overlap or describe the same work. Never sum these rows to explain a pause. Gap entries may start before a gap. Layout messages do not prove managed layout cost and paint messages do not prove visible presentation.
- SuppressedSinceLast counts skipped slow events for the same phase at the probe. A final suppressed burst may have no following event. Missing fields, absent hooks, recorder drops and empty tables cannot establish absence of work.
- This report omits existing_ui_timing rows, native captions and unrecognized control names. Inspect the preserved source capture at Logs\Diagnostics\ecc-diagnostics-<session>-NNN.jsonl and review privacy before sharing.
- memory-retention.csv separates BackgroundCaptureMs (legacy CaptureMs) from UiSnapshotCaptureMs, the UI thread's collection time for the most recently published frame. UiSnapshotAgeMs measures that frame's age. The two costs belong to separate intervals and must not be added. Busy, absent and failed queries leave counts unknown. Check each owner status alongside the overall reason.
- memory-snapshot-health.csv shows recorded UI health transitions and capture errors. A single failed pass may emit both health and error records. Missing or repeated rows do not establish a failure count or a pause cause.
- parser-episodes.csv retains the first $episodeLimit bounded parser transitions ($parserOmitted omitted). Group by WorkerId, OwnerId and EpisodeId. PartialReturns and UnverifiedReturns count withheld returns in the episode. Phase failures accumulate per owner. A return does not verify earlier effects, UI delivery or capture completeness.
- dashboard-consumers.csv separates prepared health and timer acceptance from badge and countdown projection. Negative ages indicate future dates. Timer plans can outlive the heartbeat interval. Counts accumulate per owner except SuppressedVisits, which covers the gap since its previous notice. LastDequeueWaitMs measures refresh mailbox residence. No row certifies native paint or provider health.
- player-observations.csv shows transitions. RequestId identifies the poll and ObservationId identifies the reading. ObservedZero refers to a direct reading at acquisition. TrustedZero requires a fresh direct result in this check. Age refers to the original observation. A request window cannot prove that an untagged log line answered a particular command. Blank counts and ages are unknown. Header totals are display estimates.
- metrics-cycles.csv shows transitions and summaries. CallsReturned describes worker control flow. Check provider failures, field quality and history admission separately. Last-valid ages describe observed readings even if history refused the sample. Blank numbers are unknown. Optional hardware may be absent in a completed cycle.
- sensor-release.csv shows cumulative wrapper counts, passive samples and worker cleanup passes in capture order. Provider cleanup IDs are separate from wrapper IDs. LastOutcome describes one slot. Check both pending flags and errors. Unknown categories include older captures. A returned call cannot verify physical release or prove a leak.
- font-release.csv combines periodic samples and release notices. Repeated revisions share cumulative totals. FailedZeroReference counts failed unused entries. FailedWithReferences still has live bindings. Blank breakdowns are unknown. Returned disposal and registry removal are distinct from physical release. These counts cannot establish a leak.
- memory-owners.csv follows memory-retention.csv in capture order. Sample is the one-based data row. Compare cumulative counts only within the same owner lifetime. History age uses the last history advance. Empty fields are unknown. Graph detail rows distinguish the compact GraphOwnerId from the detail OwnerId and include cumulative timer counts. Returned disposal calls do not prove physical release or explain process memory growth.
- resource-samples.csv includes GC counts, queues, collection cost and drops. First/last/maximum values describe the retained samples and do not establish a leak, plateau or resource release after recording stopped.
- ui-gap-resources.csv preserves native UI-thread CPU only when its validity flag is true. CPU covers its stated interval, which can differ from GapMs; GC counts and CPU context do not prove a scheduling, GC or pause cause.
- GC counts in resource samples are cumulative; GC counts on recovered gaps describe the heartbeat interval. Neither alone measures GC pause duration.
- capture-health.csv preserves available budget/termination/error markers. A session-end marker is a recording stop request. Its droppedDiagnosticEvents value is sampled before admitting that marker and cannot include losses during later drain. Queue saturation can also drop the marker itself. A capture_limit marker records the budget boundary. Only a valid final session_terminal supplies recorder totals. budgetDrops includes remainingQueue before abandonment plus the rejected event at the limit. Never add the backlog again.
- Recorder evidence cannot establish ECC shutdown or delivery to other sinks. Missing evidence can mean active, truncated, lost or failed recording. Writer failure may only appear in the separate Program journal.
- ui-gap-context.csv and ui-gap-delivery.csv join recorded UTC timestamps/durations. Publication delay, clock changes, sampling, thresholds and dropped records limit these estimates; overlap is not proof of cause. Only positive interval intersections count, and their clipped union avoids double-counting duplicates.
- Candidate stage time belongs to the whole delivery pass, not necessarily its intersecting portion. Adjacent resource samples may be distant: inspect the displayed ages and recording health. No matching delivery record does not prove no delivery work occurred.
- ui-spans.csv identifies UI threads from captured ui_ready markers, pairs start/end IDs and checks UTC versus monotonic duration within a 50 ms guard. Invalid clocks, thread mismatches and incomplete pairs cannot establish UI timing. Thread identity before/after those markers is inferred from the recorded ID; OS thread-ID reuse remains a limitation.
- WindowOutsideCapturedChildrenMs subtracts only the union of safely linked captured direct children from that span's UTC window. It is not exclusive CPU/self time: missing instrumentation, waits, callbacks and recorder overhead can remain. Cyclic/conflicting/out-of-bounds parent links are not used for subtraction.
- ui-gap-span-coverage.csv unions nested UI span windows without double-counting. Its uncovered gap window is not unexplained CPU time. ui-gap-spans.csv keeps whole-span residuals separate from estimated overlap; do not add parent/child rows or infer exclusive stage attribution.
"@
Publish-EccReaderSummary $summaryFile $text
Write-Output $OutputDirectory
} catch {
    $operatorFailure=$_
    throw
} finally {
    try{if($reportLease){$reportLease.Dispose()}}
    finally{if($operatorClock){Stop-EccOperatorLog $operatorAction $operatorClock $operatorFailure}}
}
