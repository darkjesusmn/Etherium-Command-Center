$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot PzLifecycleWorker.psm1) -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1) -ErrorAction Stop

function Initialize-EccPzRequestService {
    param([hashtable]$SharedState)
    Initialize-EccPzLifecycleTypes
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try {
        if(-not $SharedState.PzLifecycleCoordinator){$SharedState.PzLifecycleCoordinator=[Ecc.PzLifecycleCountdown]::new()}
        if(-not $SharedState.PzScheduledAttempts){$SharedState.PzScheduledAttempts=[hashtable]::Synchronized(@{})}
    } finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Test-EccPzLifecyclePending {
    param([hashtable]$SharedState,[string]$Prefix='')
    $slot=$SharedState.PzLifecycleRequest
    $finished=$slot -and $slot.Operation -and $slot.Operation.Snapshot().State -in @('Succeeded','Failed','Cancelled') -and $SharedState.PzLifecycleCoordinator.OwnedCount -eq 0
    if($finished){
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try {if([object]::ReferenceEquals($slot,$SharedState.PzLifecycleRequest)){$SharedState.PzLifecycleRequest=$null;$slot=$null}}
        finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    }
    return ($null -ne $slot -and (-not $Prefix -or $slot.Prefix -eq $Prefix.ToUpperInvariant()))
}
function Start-EccPzLifecycleRequest {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Stop','Restart')][string]$Action,
        [ValidateSet('Ecc','Discord','Scheduled','Idle')][string]$Source='Ecc',[hashtable]$IdlePolicy)
    $key=$Prefix.ToUpperInvariant()
    if($Source -eq 'Idle' -and $Action -ne 'Stop'){return @{Accepted=$false;Reason='Idle policy can only request Stop.'}}
    if($SharedState.AppClosing){return @{Accepted=$false;Reason='ECC is closing; new PZ requests are refused.'}}
    if(-not $SharedState.EccOperations.Manager){return @{Accepted=$false;Reason='ECC operations are unavailable; PZ request was not started.'}}
    Initialize-EccPzRequestService $SharedState
    $null=Test-EccPzLifecyclePending $SharedState
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try {
        if($SharedState.AppClosing){return @{Accepted=$false;Reason='ECC is closing; new PZ requests are refused.'}}
        if($SharedState.PzLifecycleRequest){return @{Accepted=$false;Reason=('PZ '+$SharedState.PzLifecycleRequest.Action+' is already pending. Cancel it in Operations before requesting another action.')}}
        # Capture the selected launch before yielding to the operation queue.
        # The worker still validates the native process and writer on each send.
        $entry=$SharedState.RunningServers[$key]
        $profile=$SharedState.Profiles[$key]
        $sourceInfo=if($SharedState.GameLogSources){$SharedState.GameLogSources[$key]}
        if(!$entry.Pid -or !$profile -or !$entry.Process -or !$SharedState.StdinHandles[$key]){
            return @{Accepted=$false;Reason='The selected PZ launch is no longer available. Refresh server status.'}
        }
        $target=@{Entry=$entry;Process=$entry.Process;ProcessId=$entry.Pid;StartTime=$entry.StartTime;Profile=$profile
            Stdin=$SharedState.StdinHandles[$key];LogIdentity=$sourceInfo.Identity;Files=@($sourceInfo.Files)
            ProfileSchedule=$profile.ScheduledRestartEnabled;Schedule=$SharedState.Settings.ScheduledRestartEnabled
            Interval=$SharedState.Settings.ScheduledRestartHours}
        # Only one long PZ request occupies the two-slot general worker pool. The
        # other slot remains available; competing profiles get explicit feedback.
        $slot=[hashtable]::Synchronized(@{Prefix=$key;Action=$Action;Source=$Source;Operation=$null;NoticePublication='Pending'})
        $SharedState.PzLifecycleRequest=$slot
    } finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    # Never call the operation manager while holding SharedState.SyncRoot: its
    # diagnostic path reads SharedState while holding its own admission gate.
    try {
        $work={param($Operation,$Arguments)
            Import-Module $Arguments.Module -ErrorAction Stop
            Import-Module (Join-Path (Split-Path $Arguments.Module) Logging.psm1) -ErrorAction Stop
            Import-Module (Join-Path (Split-Path $Arguments.Module) ProfileManager.psm1) -ErrorAction Stop
            $Operation.Report('Checking PZ players before the lifecycle request')
            Invoke-EccPzLifecycleWorker -SharedState $Arguments.State -Prefix $Arguments.Prefix -Action $Arguments.Action -Source $Arguments.Source -Coordinator $Arguments.State.PzLifecycleCoordinator -OperationContext $Operation -IdlePolicy $Arguments.IdlePolicy -ExpectedRequest $Arguments.Target
        }
        if($Source -ne 'Idle'){$IdlePolicy=$null}
        elseif(-not $IdlePolicy){
            $idleProfile=$SharedState.Profiles[$key]
            $idlePolicy=@{Profile=$idleProfile;StartupMinutes=[string]$idleProfile.ShutdownIfNoPlayersAfterStartupMinutes;EmptyMinutes=[string]$idleProfile.ShutdownIfEmptyAfterLastPlayerLeavesMinutes}
        }
        $requestArgs=@{Module=(Join-Path $PSScriptRoot PzLifecycleWorker.psm1);State=$SharedState;Prefix=$key;Action=$Action;Source=$Source;IdlePolicy=$idlePolicy;Target=$target}
        $admission=$SharedState.EccOperations.Manager.Submit(($Action+' '+$SharedState.Profiles[$key].GameName),'server:'+$key,$work.ToString(),$requestArgs,$true,[Ecc.Diagnostics]::CurrentId)
        if(-not $admission.Accepted){return @{Accepted=$false;Reason=$admission.Reason}}
        $operation=$admission.Operation
        $slot.Operation=$operation

        # The manager owns the operation. A log queue can accept a line and then throw.
        $publication='Unavailable'
        $enqueueAttempted=$false
        try {
            $queue=$SharedState.LogQueue
            if ($null -ne $queue) {
                $guidance=if ($Source -eq 'Idle') {'Fresh empty-player confirmation required; returned players skip this idle stop.'}
                          else {'Online-player warnings will be sent in-game.'}
                $line="[INFO][PzLifecycle][$key] $Action accepted from $Source; queued operation=$($operation.Id). $guidance"
                $enqueueAttempted=$true
                [void]$queue.Enqueue($line)
                $publication='Queued'
            }
        } catch { $publication=if ($enqueueAttempted) {'Unconfirmed'} else {'Failed'} }
        $slot.NoticePublication=$publication
        $health=if ($publication -eq 'Unconfirmed') {'Failed'} else {$publication}
        Set-EccDiagnosticPublication $SharedState ServerManager $health
        $reason=if ($Source -eq 'Idle') {'Idle check queued. Stop requires a fresh confirmed-empty response; returned players cancel it.'}
                else {'Request queued. Online players receive the in-game five-minute countdown before save/stop.'}
        return @{Accepted=$true;Operation=$operation;Reason=$reason;NoticePublication=$publication}
    } finally {
        if(-not $slot.Operation){
            [Threading.Monitor]::Enter($SharedState.SyncRoot)
            try {if([object]::ReferenceEquals($slot,$SharedState.PzLifecycleRequest)){$SharedState.PzLifecycleRequest=$null}}
            finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        }
    }
}
function Invoke-EccPzExitStop {
    param([hashtable]$SharedState,[string]$Prefix)
    Initialize-EccPzRequestService $SharedState
    if(Test-EccPzLifecyclePending $SharedState){throw 'An accepted PZ operation is still pending; exit stop must wait for its release.'}
    $progress=[pscustomobject]@{State=$SharedState;IsCancellationRequested=$false}
    $progress|Add-Member ScriptMethod ThrowIfCancellationRequested {}
    $progress|Add-Member ScriptMethod Report {
        param($stage,$completed=-1,$total=0)
        $this.State.AppShutdownPhase=[string]$stage
        Write-EccShutdownProgressNotice -SharedState $this.State -Message $stage -ProjectZomboid
    }
    return Invoke-EccPzLifecycleWorker -SharedState $SharedState -Prefix $Prefix -Action Stop -Source EccExit -Coordinator $SharedState.PzLifecycleCoordinator -OperationContext $progress
}
Export-ModuleMember -Function Initialize-EccPzRequestService,Test-EccPzLifecyclePending,Start-EccPzLifecycleRequest,Invoke-EccPzExitStop

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.PzLifecycleRequests' $script:eccImportClock $false}
