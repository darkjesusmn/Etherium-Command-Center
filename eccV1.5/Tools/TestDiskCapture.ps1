param([switch]$DebugMode,[ValidatePattern('^[a-f0-9]{32}$')][string]$RequestId=[guid]::NewGuid().ToString('N'),[switch]$PassThru)
# Explicit standalone recording; no ECC/operator preferences are read or changed.
# Human timing is opt-in, while structured result/failure artifacts are always
# prepared for this diagnostic request, including partial native outcomes.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$fixture=Join-Path $root ('Docs/Task-10-PerformanceHistory/DiskCapture-'+(Get-Date -Format yyyyMMdd-HHmmss-fff))
[void][IO.Directory]::CreateDirectory($fixture)
$result=$null;$primary=$null;$publication=$null;$resultWriteReturned=$false
$metadataStatus='unavailable';$administrator=$null
try {
    $sources=@('Modules/DiskTraceSession.cs','Modules/DiskTraceConsumer.cs','Modules/DiskTraceDecoder.cs','Modules/DiskTraceCorrelation.cs','Modules/DiskProcessIdentity.cs','Modules/ProfileDiskActivity.cs','Modules/ProfileDiskCapture.cs','Tools/DiskCaptureFixture.cs')|ForEach-Object {Join-Path $root $_}
    $assembly=Join-Path $fixture writer-fixture.exe
    Add-Type -Path $sources -OutputAssembly $assembly -OutputType ConsoleApplication -ReferencedAssemblies System.Core
    [void][Reflection.Assembly]::LoadFrom($assembly)
    # Retain the result before Run so native/original and independent cleanup
    # evidence is still available if Run throws. Run executes on this caller;
    # only its native reader/owned writers have their existing thread boundaries.
    $result=[DiskCaptureFixture+Result]::new()
    $result.CaptureId=$RequestId
    if($DebugMode){Write-Host '[DEBUG] ECC is starting its finite standalone capture on this diagnostic caller: test owned gated writers, request a trace session, verify writer identities, then seal attribution and attempt cleanup. Permission refusal is a separate outcome.'}
    [void][DiskCaptureFixture]::Run($fixture,$result)
    if(-not $result.Passed){throw 'Controlled finite capture did not satisfy its acceptance contract.'}
}catch{$primary=$_}
# Optional token metadata cannot replay or relabel a completed native action.
try{
    $identity=[Security.Principal.WindowsIdentity]::GetCurrent()
    try{$administrator=([Security.Principal.WindowsPrincipal]::new($identity)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)}finally{$identity.Dispose()}
    $metadataStatus='available'
}catch{$metadataStatus='unavailable'}
$report=@{Passed=($null -eq $primary);Result=$result;AdministratorToken=$administrator;TokenMetadataStatus=$metadataStatus;PointerBits=([IntPtr]::Size*8);ReportedOsVersion=[Environment]::OSVersion.Version.ToString();Fixture=$fixture;ReportState='prepared';LiveReads=$false;LiveWrites=$false;IntegratedIntoMetricsWorker=$false;CertifiedLiveIntervals=$false;NativeKernelKeyIndependentlyVerified=$false;Boundaries='Explicit standalone diagnostic. Permission refusal may satisfy its refusal contract without capture acceptance. Source counters, returned cleanup, file lengths, native transport and verified profile attribution remain separate. Result prepared is not proof of report persistence or a live ECC interval.'}
try{$report|ConvertTo-Json -Depth 16|Set-Content -LiteralPath (Join-Path $fixture result.json) -Encoding UTF8;$resultWriteReturned=$true}catch{$publication=$_}
if($primary -or $publication){
    # The exception text can contain a local path or the script input.
    # Preserve the native primary outcome even when cleanup also failed.
    $cause=if(!$primary){'report_write_failed'}elseif(!$result){'setup_failed'}else{$result.OriginalErrorKind}
    $failed=@{RequestId=$RequestId;Passed=$false;Error=$cause;Result=$result;ResultReportWriteReturned=$resultWriteReturned;ReportErrorKind=if($publication){'report_write_failed'}else{'none'};LiveReads=$false;LiveWrites=$false}
    try{$failed|ConvertTo-Json -Depth 16|Set-Content -LiteralPath (Join-Path $fixture failure.json) -Encoding UTF8}catch{if(-not $publication){$publication=$_}}
}
if($resultWriteReturned){
    $outcome=if($result){$result.Outcome}else{'setup_failed'}
    $explanation=switch($outcome){
      'refused' {'Windows tracing was unavailable; this is a refusal result and does not verify capture.'}
      'verified_finite' {'The finite identity-bound capture passed; ongoing live ECC intervals remain unverified.'}
      'incomplete' {'The finite capture did not satisfy its attribution/delivery contract.'}
      'cancelled' {'The diagnostic was cancelled; check retained ownership before retrying.'}
      'failed_with_cleanup' {'Capture failed and cleanup also failed; the original cause and uncertain ownership are retained.'}
      'cleanup_failed' {'Cleanup failed; returned acquisition evidence does not establish release.'}
      default {'The diagnostic failed; consult the retained partial result and original error.'}
    }
    Write-Host ('ECC standalone capture ended: '+$outcome+'. '+$explanation+' Diagnostic report write returned: '+(Join-Path $fixture result.json))
}
if($DebugMode -and $result){Write-Host ('[DEBUG] ECC standalone capture ran on its diagnostic caller. Execution excludes cleanup; cleanup return does not certify a disk interval. phase='+$result.PhaseBeforeCleanup+'; executionMs='+$result.ExecutionMs+'; cleanupMs='+$result.CleanupMs+'; totalMs='+$result.TotalMs+'; cleanupReturned='+$result.CleanupReturned+'.')}
if($DebugMode -and $result){foreach($phase in $result.PhaseTimings){Write-Host ('[DEBUG] ECC standalone phase '+$phase.Phase+' ran on caller thread '+$phase.CallerThreadId+' for '+$phase.ExecutionMs+' ms; elapsed range '+$phase.StartedElapsedMs+' to '+$phase.EndedElapsedMs+' ms. These phases exclude report publication and do not measure exclusive kernel time.')}}
if($primary){throw "Drive capture request=$RequestId failed ($cause). Check the failed phase and cleanup status in failure.json before retrying."}
if($publication){throw "Drive capture request=$RequestId returned but result.json could not be saved. Check available space and write access before another run."}
if($PassThru){[pscustomobject]@{Outcome=$result.Outcome;StartError=$result.StartError}}
