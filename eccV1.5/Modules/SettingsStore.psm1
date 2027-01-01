$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot Operations.psm1)
Import-Module (Join-Path $PSScriptRoot ProfileStore.psm1)
Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1)

function Remove-EccSettingsTemporary {
    param([string]$Temporary,[string]$Path,$Operation=$null)
    if(-not $Temporary){return}
    Assert-EccPortableWrite $Temporary
    if([IO.Path]::GetFileName($Temporary) -notmatch '^\.ecc-settings-[a-f0-9]{32}\.tmp$' -or [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Temporary)) -ine [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Path))){throw 'Settings temporary-file ownership could not be verified.'}
    if([IO.File]::Exists($Temporary)){[IO.File]::Delete($Temporary);Write-EccOperationDebugDecision $Operation 'settings-temporary-released'}
}
function _GetEccSettingsFailureKind {
    param($Failure)
    if(-not $Failure){return 'none'}
    try{$e=$Failure.Exception.GetBaseException();if($e -is [OperationCanceledException]){return 'cancelled'};if($e -is [UnauthorizedAccessException]){return 'access_denied'};if($e -is [IO.IOException]){return 'io'};if($e -is [InvalidOperationException]){return 'invalid_operation'}}catch{}
    return 'other'
}
function _PublishEccSettingsEvidence {
    param([hashtable]$SharedState,[hashtable]$Receipt,[ValidateSet('write','completion')][string]$Kind)
    # Never serialize the private receipt: ErrorRecords can retain settings,
    # caller scopes and file names. Only authored flags/categories/times enter
    # human output. The operation manager retains its existing normal errors.
    try{
        if($Kind -eq 'write' -and ($Receipt.CleanupFailure -or ($Receipt.PrimaryFailure -and $Receipt.CommitReturned))){
            $message=if($Receipt.CommitReturned){'ECC settings-file replacement returned before a later failure. The file may already be updated; current ECC/UI settings may differ. Review the failure before saving again.'}else{'ECC could not confirm settings temporary-file cleanup. The existing settings owner retains its cleanup reference; review the failure before retrying.'}
            $sent=$false;try{if($SharedState){$sent=(Write-EccDiagnosticQueue $SharedState Operations $message WARN) -eq 'Queued'}}catch{}
            if(-not $sent){try{Write-Host ('[WARN][Settings] '+$message) -ForegroundColor Yellow}catch{}}
        }
        if(-not $SharedState -or -not (Test-EccHumanDebugEnabled $SharedState.Settings)){return}
        if($Kind -eq 'write'){
            $message='ECC settings write ended on caller thread={0}: outcome={1}, file replacement attempted/returned={2}/{3}, result prepared={4}, current temporary cleanup attempted/returned={5}/{6}, prior cleanup returned={7}. Original={8}, cleanup={9}. Started UTC={10}, ended UTC={11}; body and cleanup elapsedMs={12:N2}, prepareMs={13:N2}, temporaryWriteMs={14:N2}, replaceMs={15:N2}, resultReportMs={16:N2}, cleanupMs={17:N2}. Returned replacement is not readback verification; settings publication, continuation, worker delivery and UI application remain separate. Operation owns queue wait; observer cost follows this measured window.' -f [Threading.Thread]::CurrentThread.ManagedThreadId,$Receipt.Outcome,$Receipt.CommitAttempted,$Receipt.CommitReturned,$Receipt.ResultPrepared,$Receipt.CleanupAttempted,$Receipt.CleanupReturned,$Receipt.PriorCleanupReturned,(_GetEccSettingsFailureKind $Receipt.PrimaryFailure),(_GetEccSettingsFailureKind $Receipt.CleanupFailure),$Receipt.StartedUtc,$Receipt.FinishedUtc,$Receipt.ElapsedMs,$Receipt.Phases.prepare,$Receipt.Phases.temporary_write,$Receipt.Phases.replace,$Receipt.Phases.result_report,$Receipt.Phases.cleanup
        }else{
            $message='ECC settings completion ended on caller thread={0}: outcome={1}, worker reported success={2}, observed file replacement returned={3}, shared settings published={4}, continuation attempted/returned={5}/{6}, discarded={7}. Started UTC={8}, ended UTC={9}; elapsedMs={10:N2}, settingsPublicationMs={11:N2}, continuationMs={12:N2}, bookkeepingMs={13:N2}. Legacy Saved flag={14} is preserved. Returned continuation does not confirm native UI application, reload, server action or physical release; a failed callback does not roll back the file or earlier shared publication.' -f [Threading.Thread]::CurrentThread.ManagedThreadId,$Receipt.Outcome,$Receipt.WorkerSucceeded,$Receipt.FileCommitReturned,$Receipt.SettingsPublished,$Receipt.ContinuationAttempted,$Receipt.ContinuationReturned,$Receipt.Discarded,$Receipt.StartedUtc,$Receipt.FinishedUtc,$Receipt.ElapsedMs,$Receipt.Phases.publication,$Receipt.Phases.continuation,$Receipt.Phases.bookkeeping,$Receipt.LegacySaved
        }
        [void](Write-EccDiagnosticQueue $SharedState Operations $message DEBUG)
    }catch{} # Evidence cannot alter a disk result, callback or original failure.
}
function Write-EccSettingsFile {
    param([string]$Path,[hashtable]$Settings,$Operation,[hashtable]$Slot,[hashtable]$SharedState)
    $temporary='';$span=$null;$clock=[Diagnostics.Stopwatch]::StartNew()
    $r=@{StartedUtc=[datetime]::UtcNow.ToString('o');FinishedUtc='';ElapsedMs=0.0;ObserverMs=0.0;Phase='prepare';Phases=@{};Outcome='in_progress';PriorCleanupAttempted=$false;PriorCleanupReturned=$false;TemporaryWritten=$false;CommitAttempted=$false;CommitReturned=$false;ResultPrepared=$false;CleanupAttempted=$false;CleanupReturned=$false;PrimaryFailure=$null;CleanupFailure=$null;RecorderFailure=$null}
    # Private cause/ownership receipt belongs to the existing settings slot.
    # It is not returned as operation payload and must never be logged wholesale.
    if($Slot){$Slot.WriteReceipt=$r}
    try{ $span=[Ecc.Diagnostics]::Begin('settings:file-write','SettingsStore.psm1:Write-EccSettingsFile',$null) }catch{$r.RecorderFailure=$_}
    try{
        $at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{
            if(-not [IO.Path]::IsPathRooted($Path)){throw 'Settings path must be absolute.'}
            Assert-EccPortableWrite $Path
            $Path=[IO.Path]::GetFullPath($Path);$directory=[IO.Path]::GetDirectoryName($Path)
            $temporary=Join-Path $directory ('.ecc-settings-'+[guid]::NewGuid().ToString('N')+'.tmp')
            Write-EccOperationDebugDecision $Operation 'settings-write-start'
            if($Slot -and $Slot.PriorTemporary){$r.PriorCleanupAttempted=$true;Remove-EccSettingsTemporary $Slot.PriorTemporary $Slot.PriorPath $Operation;$r.PriorCleanupReturned=$true;$Slot.PriorTemporary=''}
            if($Slot){$Slot.Temporary=$temporary}
            $Operation.Report('Preparing settings snapshot',10,100)
            $text=$Settings|ConvertTo-Json -Depth 30
            Write-EccOperationDebugDecision $Operation 'settings-json-characters' $text.Length
            [void][IO.Directory]::CreateDirectory($directory)
        }finally{$r.Phases.prepare=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $r.Phase='temporary_write';$at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{
            $Operation.Report('Writing settings file',40,100)
            [IO.File]::WriteAllText($temporary,$text,[Text.UTF8Encoding]::new($true));$r.TemporaryWritten=$true
            Write-EccOperationDebugDecision $Operation 'settings-temporary-written'
        }finally{$r.Phases.temporary_write=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $r.Phase='replace';$at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{
            $Operation.Report('Replacing settings file',80,100)
            $r.CommitAttempted=$true
            if([IO.File]::Exists($Path)){[IO.File]::Replace($temporary,$Path,[NullString]::Value)}else{[IO.File]::Move($temporary,$Path)}
            $r.CommitReturned=$true
            Write-EccOperationDebugDecision $Operation 'settings-replacement-committed'
            try{[Ecc.Diagnostics]::Note('settings-replacement-returned')}catch{$r.RecorderFailure=$_}
        }finally{$r.Phases.replace=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $r.Phase='result_report';$at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{$Operation.Report('Settings written',100,100);$r.ResultPrepared=$true;return @{Success=$true;Saved=$true;Message='Settings file written.'}}finally{$r.Phases.result_report=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
    }catch{$r.PrimaryFailure=$_;Write-EccOperationDebugDecision $Operation 'settings-write-failed';throw}
    finally{
        $at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{
            if($temporary){$r.CleanupAttempted=$true;Remove-EccSettingsTemporary $temporary $Path $Operation;$r.CleanupReturned=$true;if($Slot){$Slot.Temporary=''}}
            if(-not $r.PrimaryFailure){Write-EccOperationDebugDecision $Operation 'settings-write-finished'}
        }catch{
            $r.CleanupFailure=$_;Write-EccOperationDebugDecision $Operation 'settings-cleanup-failed'
            # Retain exact temporary ownership even when a failed cleanup may
            # already have removed it. Existing next-save prior cleanup owns retry.
        }finally{$r.Phases.cleanup=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $clock.Stop();$r.ElapsedMs=$clock.Elapsed.TotalMilliseconds;$r.FinishedUtc=[datetime]::UtcNow.ToString('o')
        $cause=if($r.PrimaryFailure){$r.PrimaryFailure}else{$r.CleanupFailure}
        $r.Outcome=if($cause){if(( _GetEccSettingsFailureKind $cause) -eq 'cancelled'){if($r.CommitReturned){'cancelled_after_commit'}else{'cancelled_before_commit'}}elseif($r.CommitReturned){'failed_after_commit'}else{'failed_before_commit'}}else{'write_and_cleanup_returned'}
        if($cause){try{$cause.Exception.Data['Ecc.SettingsWriteReceipt']=$r;$cause.Exception.GetBaseException().Data['Ecc.SettingsWriteReceipt']=$r}catch{}}
        # Exactly one error on this owner precedes its terminal record. Cleanup
        # failure does not replace an already-in-flight original ErrorRecord.
        if($span){
            try{if($cause){[Ecc.Diagnostics]::Error($span,$cause.Exception.GetBaseException().GetType().FullName,$null)}}
            catch{$r.RecorderFailure=$_}
            finally{$span.Outcome=$r.Outcome}
        }
        $observerAt=[Diagnostics.Stopwatch]::GetTimestamp()
        try{_PublishEccSettingsEvidence $SharedState $r write}catch{}
        try{if($span){[Ecc.Diagnostics]::End($span)}}catch{$r.RecorderFailure=$_}
        $r.ObserverMs=([Diagnostics.Stopwatch]::GetTimestamp()-$observerAt)*1000.0/[Diagnostics.Stopwatch]::Frequency
        if($r.CleanupFailure -and -not $r.PrimaryFailure){throw $r.CleanupFailure}
    }
}
function Complete-EccSettingsWrite {
    param([hashtable]$SharedState,[hashtable]$Slot,$Record,[scriptblock]$OnSaved,[switch]$Discarded)
    $span=$null;$clock=[Diagnostics.Stopwatch]::StartNew()
    $fileCommitReturned=$null
    # Legacy callers may not have a writer receipt. Missing/malformed facts are
    # unknown; never format arbitrary slot data as a trusted commit flag.
    try{if($Slot.WriteReceipt -is [hashtable] -and $Slot.WriteReceipt.CommitReturned -is [bool]){$fileCommitReturned=$Slot.WriteReceipt.CommitReturned}}catch{}
    $c=@{StartedUtc=[datetime]::UtcNow.ToString('o');FinishedUtc='';ElapsedMs=0.0;Phases=@{};Outcome='in_progress';WorkerSucceeded=$false;FileCommitReturned=$fileCommitReturned;SettingsPublished=$false;ContinuationAttempted=$false;ContinuationReturned=$false;Discarded=[bool]$Discarded;LegacySaved=$null;PrimaryFailure=$null;RecorderFailure=$null}
    $Slot.CompletionReceipt=$c
    # The dispatcher's current span can be unrelated to the save request.
    try{$span=[Ecc.Diagnostics]::Begin('settings:completion','SettingsStore.psm1:Complete-EccSettingsWrite',$Slot.DiagnosticParentId)}catch{$c.RecorderFailure=$_}
    try{
        if($Record.State -eq 'Succeeded'){
            $c.WorkerSucceeded=$true
            $at=[Diagnostics.Stopwatch]::GetTimestamp()
            try{$SharedState.Settings=$Slot.Snapshot;$c.SettingsPublished=$true;$Slot.Error='';$Slot.Saved=$true}finally{$c.Phases.publication=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
            if(-not $Discarded -and $OnSaved){
                $c.ContinuationAttempted=$true;$at=[Diagnostics.Stopwatch]::GetTimestamp()
                try{& $OnSaved $Slot.Snapshot;$c.ContinuationReturned=$true}finally{$c.Phases.continuation=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
            }
        }else{
            $Slot.Error=if($Record.Message){[string]$Record.Message}else{'Settings were not written. Retry saving.'}
            $Slot.Saved=$false
        }
    }catch{$c.PrimaryFailure=$_;throw}
    finally{
        # Preserve legacy Saved/close/reload policy. Separate evidence describes
        # file commit, shared publication and callback return without replay or
        # treating callback return as completed native application.
        $at=[Diagnostics.Stopwatch]::GetTimestamp()
        try{$Slot.Snapshot=$null;$Slot.Busy=$false}finally{$c.Phases.bookkeeping=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $clock.Stop();$c.ElapsedMs=$clock.Elapsed.TotalMilliseconds;$c.FinishedUtc=[datetime]::UtcNow.ToString('o');$c.LegacySaved=if($Slot.Saved -is [bool]){$Slot.Saved}else{$null}
        $c.Outcome=if($c.PrimaryFailure){if($c.SettingsPublished){'completion_failed_after_publication'}else{'completion_failed_before_publication'}}elseif(-not $c.WorkerSucceeded){'worker_non_success'}elseif($Discarded){'shared_published_continuation_discarded'}elseif($c.ContinuationReturned){'continuation_returned'}else{'shared_published_without_continuation'}
        if($span){
            try{if($c.PrimaryFailure){[Ecc.Diagnostics]::Error($span,$c.PrimaryFailure.Exception.GetBaseException().GetType().FullName,$null)}}
            catch{$c.RecorderFailure=$_}
            finally{$span.Outcome=$c.Outcome}
        }
        try{_PublishEccSettingsEvidence $SharedState $c completion}catch{}
        try{if($span){[Ecc.Diagnostics]::End($span)}}catch{$c.RecorderFailure=$_}
    }
}
function Start-EccSettingsWrite {
    param([hashtable]$SharedState,[hashtable]$Settings,[string]$Path,[Windows.Forms.Form]$Owner,[scriptblock]$OnSaved,[string]$Name='Save settings')
    if(-not $SharedState -or $null -eq $Settings){throw 'Settings state and snapshot are required.'}
    if(-not [IO.Path]::IsPathRooted($Path)){throw 'Settings path must be absolute.'}
    if($SharedState.SettingsWrite.Busy){throw 'A settings write is still running. Wait for its result before saving again.'}
    if($SharedState.LogCleanupTransaction){throw 'Wait for ECC log cleanup and logging restoration before saving settings.'}
    $previous=$SharedState.SettingsWrite
    $prior=if($previous.Temporary){$previous.Temporary}else{$previous.PriorTemporary}
    $priorPath=if($previous.Temporary){$previous.Path}else{$previous.PriorPath}
    $slot=@{Busy=$true;Saved=$false;Error='';Snapshot=(Copy-EccProfileData $Settings);Id='';Path=$Path;Temporary='';PriorTemporary=$prior;PriorPath=$priorPath}
    $finish=Get-Command Complete-EccSettingsWrite
    $complete={param($record,$data)& $finish $SharedState $slot $record $OnSaved}.GetNewClosure()
    $discard={param($record)& $finish $SharedState $slot $record -Discarded}.GetNewClosure()
    $admission=Start-EccOperation -Name $Name -ResourceKey 'settings-store' -Owner $Owner -OnCompleted $complete -OnDiscarded $discard -Arguments @{Module=(Join-Path $PSScriptRoot SettingsStore.psm1);Path=$Path;Settings=$slot.Snapshot;Slot=$slot;SharedState=$SharedState} -Worker {
        param($Operation,$Arguments)
        Import-Module $Arguments.Module -ErrorAction Stop
        try{Write-EccSettingsFile $Arguments.Path $Arguments.Settings $Operation $Arguments.Slot -SharedState $Arguments.SharedState}finally{$Arguments.Clear()}
    }
    if(-not $admission.Accepted){throw ('Settings write could not be queued: '+$admission.Reason)}
    $slot.Id=$admission.Operation.Id
    $slot.DiagnosticParentId=$admission.Operation.DiagnosticParentId
    $SharedState.SettingsWrite=$slot
    return $admission
}
Export-ModuleMember -Function Write-EccSettingsFile,Start-EccSettingsWrite

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.SettingsStore' $script:eccImportClock $false}
