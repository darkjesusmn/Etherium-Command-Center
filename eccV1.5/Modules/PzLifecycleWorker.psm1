$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Explicit worker entry only. Importing this module does not route/start a lifecycle action.
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1) -ErrorAction Stop

function Initialize-EccPzLifecycleTypes {
    # Existing BoundedLogReader may already be an in-memory Add-Type assembly. Compile
    # the same source under a private helper name rather than referencing a missing DLL.
    [Threading.Monitor]::Enter([AppDomain]::CurrentDomain)
    try {
        if(-not ('Ecc.PzLifecycleCountdown' -as [type])) { Add-Type -LiteralPath (Join-Path $PSScriptRoot PzLifecycleCountdown.cs) -ErrorAction Stop }
        if(![Ecc.PzLifecycleCountdown].GetMethod('ClaimRecheck')){throw 'PZ countdown types are outdated. Restart ECC before requesting a lifecycle action.'}
        if(-not ('Ecc.PzPlayerQuery' -as [type])) {
            $reader=[IO.File]::ReadAllText((Join-Path $PSScriptRoot BoundedLogReader.cs)) -replace '\bBoundedLogReader\b','PzQueryLogReader'
            $query=[IO.File]::ReadAllText((Join-Path $PSScriptRoot PzPlayerQuery.cs)) -replace '\bBoundedLogReader\b','PzQueryLogReader'
            $using=@([regex]::Matches($reader+"`n"+$query,'(?m)^using [^;]+;')|ForEach-Object {$_.Value}|Select-Object -Unique)
            $body=[regex]::Replace($reader+"`n"+$query,'(?m)^using [^;]+;','')
            Add-Type -TypeDefinition (($using -join "`n")+"`n"+$body) -ErrorAction Stop
        }
        if(-not ('Ecc.PzCommandWrite' -as [type])) { Add-Type -LiteralPath (Join-Path $PSScriptRoot PzCommandWrite.cs) -ErrorAction Stop }
    } finally { [Threading.Monitor]::Exit([AppDomain]::CurrentDomain) }
}

function Get-EccPzLifecycleBinding {
    param([hashtable]$SharedState,[string]$Prefix,$Expected)
    Import-Module (Join-Path $PSScriptRoot LogRefresh.psm1) -ErrorAction Stop
    $key=$Prefix.ToUpperInvariant()
    $profile=$SharedState.Profiles[$key];$entry=$SharedState.RunningServers[$key]
    if(-not $profile -or (Get-EccLogKnownGame $profile) -ne 'projectzomboid'){throw 'PZ lifecycle requires a Project Zomboid profile.'}
    if($profile.Prefix -and $profile.Prefix -ne $key){throw 'The PZ profile no longer matches the selected server.'}
    if(-not $entry -or -not $entry.Pid){throw 'Tracked PZ process is unavailable.'}
    $source=Get-EccCurrentLogSource $SharedState $key
    if(-not $source){throw 'Current PZ log source has not been verified by the log-tail worker.'}
    $files=@($source.Files|Where-Object {$_})
    $paths=@($files|Where-Object {[IO.Path]::GetFileName([string]$_) -match '(?i)(^|_)DebugLog-server\.txt$'})
    if($paths.Count -ne 1) {
        $paths=@($files|Where-Object {$entry.ServerLogPath -and [string]::Equals([string]$_,[string]$entry.ServerLogPath,[StringComparison]::OrdinalIgnoreCase)})
    }
    if($paths.Count -ne 1 -or -not [IO.Path]::IsPathRooted([string]$paths[0]) -or [string]$paths[0] -match '[*?]'){throw 'PZ query requires one unambiguous current server log file.'}
    $path=[IO.Path]::GetFullPath([string]$paths[0])
    $stdin=$SharedState.StdinHandles[$key]
    if($stdin -isnot [IO.TextWriter]){throw 'PZ lifecycle requires an owned stdin writer; window fallback is refused.'}
    # Countdown warnings and player queries bypass Send-ServerStdin. Verify
    # the published writer against the launch owner before every handoff.
    $job=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key+':Server']}
    $writer=if($job){$job.Owner.StandardInput}else{$entry.Process.StandardInput}
    if(![object]::ReferenceEquals($writer,$stdin)){throw 'PZ input does not belong to this launch.'}
    foreach($peer in @($SharedState.RunningServers.Keys)){
        if($peer -eq $key){continue}
        $other=$SharedState.RunningServers[$peer]
        if($other.ServerLogPath -eq $path -or $path -in $SharedState.GameLogSources[$peer].Files){throw 'Another server claims this player log.'}
        if($other.Pid -eq $entry.Pid -or $entry.Pid -in $other.StopProcessIdentities.Pid -or
           [object]::ReferenceEquals($SharedState.StdinHandles[$peer],$stdin)){throw 'Another server claims the PZ process or input.'}
    }
    $process=$null
    try {
        $process=[Diagnostics.Process]::GetProcessById([int]$entry.Pid)
        $started=$process.StartTime.ToUniversalTime().Ticks
        if($process.HasExited){throw 'PZ process exited.'}
        if($job -and !$job.Owner.VerifyMember($process.Id,($started-$started%10L))){throw 'PZ process is outside its launch job.'}
        if(-not $entry.Process -or $entry.Process.Id -ne $process.Id -or $entry.Process.StartTime.ToUniversalTime().Ticks -ne $started){throw 'Tracked PZ process object does not match its native identity.'}
        if($Expected -and ($Expected.ProcessId -ne $process.Id -or $Expected.StartedUtc -ne $started -or
            ![object]::ReferenceEquals($entry,$Expected.Entry) -or ![object]::ReferenceEquals($profile,$Expected.Profile) -or
            $Expected.SourceIdentity -ne [string]$source.Identity -or -not [string]::Equals($Expected.Path,$path,[StringComparison]::OrdinalIgnoreCase) -or
            -not [object]::ReferenceEquals($Expected.Stdin,$stdin))){throw 'PZ process, source or stdin ownership changed; delayed action refused.'}
        $binding=@{Prefix=$key;Profile=$profile;ProcessId=$process.Id;StartedUtc=$started;SourceIdentity=[string]$source.Identity;Path=$path;Stdin=$stdin;Entry=$entry}
        if((Get-EccLogSourceIdentity $SharedState.Profiles[$key] $SharedState.RunningServers[$key]) -ne $binding.SourceIdentity){throw 'PZ source changed during identity validation.'}
        return $binding
    } finally {if($process){$process.Dispose()}}
}

function Write-EccPzLifecycleEvent {
    param($State,[string]$Prefix,[string]$Message,[string]$Level='INFO')
    try {
        if ($null -eq $State.LogQueue) {
            Set-EccDiagnosticPublication $State ServerManager Unavailable
            return
        }
        [void]$State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$Level][PzLifecycle][$Prefix] $Message")
        Set-EccDiagnosticPublication $State ServerManager Queued
    } catch { Set-EccDiagnosticPublication $State ServerManager Failed }
}

function Write-EccPzQueryOutcome {
    param($Query,[ValidateSet('observed','failed','cancelled')][string]$Boundary)
    # One query boundary only. No raw header, path, process identity, anchor or names.
    # Diagnostics independently owns REC and Debug gating. Observer failure is optional.
    try {
        $snapshot=if($Query){$Query.Snapshot}else{$null}
        $row=@{boundary=$Boundary;stage='Unavailable';reason='construction_failed';failureKind='unknown';count=$null;remainingBytes=$null;bufferedCharacters=$null}
        foreach($field in @('BytesRead','RejectedHeaders','LastCheckedElapsedMilliseconds','Polls','ReadVisits','ReadCompleted','LinesRead','LinesExamined','CandidateHeaders','MalformedHeaders','InvalidTimeHeaders','AmbiguousTimeHeaders','StaleHeaders','FutureHeaders','VisitFailures','RecoveredEncodingBytes')){
            $key=$field.Substring(0,1).ToLowerInvariant()+$field.Substring(1)
            $row[$key]=if($snapshot){$snapshot.$field}else{$null}
        }
        if($snapshot){
            $row.stage=[string]$snapshot.Stage;$row.reason=$snapshot.Reason;$row.failureKind=$snapshot.FailureKind
            $row.count=if($snapshot.Count -ge 0){$snapshot.Count}else{$null};$row.remainingBytes=$snapshot.RemainingBytes
            $row.bufferedCharacters=$snapshot.BufferedCharacters
        }
        if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::PzQueryOutcome($row)}
    } catch {}
}

function Invoke-EccPzLifecycleWorker {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$SharedState,[Parameter(Mandatory)][string]$Prefix,
        [Parameter(Mandatory)][ValidateSet('Stop','Restart')][string]$Action,
        [ValidateSet('Ecc','Discord','Scheduled','EccExit','Idle')][string]$Source='Ecc',
        [Parameter(Mandatory)]$Coordinator,[scriptblock]$Dispatch,
        $OperationContext,[scriptblock]$WaitStep,[scriptblock]$QueryFactory,[int]$WriteTimeoutMilliseconds=5000,$IdlePolicy,$ExpectedRequest
    )
    # The caller must own a background worker, shutdown registration and admission route.
    # Tests may substitute Dispatch; production uses the expected-instance adapter.
    if($WriteTimeoutMilliseconds -lt 1 -or $WriteTimeoutMilliseconds -gt 30000){throw 'Unsafe PZ command timeout.'}
    if($Source -eq 'Idle' -and ($Action -ne 'Stop' -or -not $IdlePolicy)){throw 'Idle lifecycle requires Stop and its captured idle policy.'}
    Initialize-EccPzLifecycleTypes
    if(-not $Dispatch){$Dispatch={param($binding,$kind,$operation)
        Import-Module (Join-Path $PSScriptRoot ServerManager.psm1) -ErrorAction Stop
        Initialize-ServerManager -SharedState $SharedState
        if($Source -eq 'Idle'){
            try {
                [void](Send-DiscordGameEvent -Profile $SharedState.Profiles[$binding.Prefix] -Prefix $binding.Prefix -Event idle_shutdown -Values @{Reason='Idle timeout reached and a fresh player query confirms the server is empty. Safe shutdown beginning now.'} -SharedState $SharedState)
            } catch {
                Set-EccDiagnosticPublication $SharedState ServerManager Failed
            }
        }
        # Loading the adapter and publishing an idle notice can yield to a
        # policy edit, player return, cancellation or process replacement.
        & $checkCancel;$null=& $validate
        Invoke-PzExpectedLifecycle -Prefix $binding.Prefix -ExpectedBinding $binding -Action $kind -OperationContext $operation -ForEccExit:($Source -eq 'EccExit')
    }}
    $key=$Prefix.ToUpperInvariant();$owner=$null;$query=$null;$dispatchStarted=$false;$dispatchCompleted=$false
    $queryAttempted=$false;$queryPublished=$false;$queryBoundary='failed'
    $probe=$null;$probeToken=[guid]::Empty;$degraded=$false
    $freshQuery=$null
    $primary=$null;$cleanup=@{}
    $receipt=@{Id=[guid]::NewGuid().ToString('N');Primary='pending';Write='not_started';Warning='not_attempted';QueryCancel='not_attempted';Terminal='not_attempted';Release='not_owned';Dispatch='not_started';CleanupFailures=0}
    $validate={
        $currentBinding=Get-EccPzLifecycleBinding $SharedState $key $binding
        if($ExpectedRequest){
            if(![object]::ReferenceEquals($currentBinding.Entry,$ExpectedRequest.Entry) -or
                ![object]::ReferenceEquals($currentBinding.Entry.Process,$ExpectedRequest.Process) -or
                ![object]::ReferenceEquals($currentBinding.Profile,$ExpectedRequest.Profile) -or
                ![object]::ReferenceEquals($currentBinding.Stdin,$ExpectedRequest.Stdin) -or
                $currentBinding.ProcessId -ne $ExpectedRequest.ProcessId -or $currentBinding.Entry.StartTime -ne $ExpectedRequest.StartTime -or
                ($ExpectedRequest.LogIdentity -and ($currentBinding.SourceIdentity -ne $ExpectedRequest.LogIdentity -or $currentBinding.Path -notin $ExpectedRequest.Files))){
                throw 'The PZ target changed while the request was pending. Refresh server status.'
            }
            if($Source -eq 'Scheduled' -and ($currentBinding.Profile.ScheduledRestartEnabled -ne $ExpectedRequest.ProfileSchedule -or
                $SharedState.Settings.ScheduledRestartEnabled -ne $ExpectedRequest.Schedule -or
                $SharedState.Settings.ScheduledRestartHours -ne $ExpectedRequest.Interval)){
                throw [OperationCanceledException]::new('Scheduled restart settings changed. The PZ request was cancelled.')
            }
        }
        if($Source -eq 'Idle'){
            $currentProfile=$SharedState.Profiles[$key]
            # A return and second departure start a new window, even when
            # the configured minutes and current count happen to match.
            $window=$IdlePolicy.Window
            $obsolete=$false
            if($window){
                $current=$SharedState.PlayerActivityState[$key]
                $entry=$SharedState.RunningServers[$key]
                $obsolete=![object]::ReferenceEquals($entry,$window.Entry) -or
                    [string]$entry.Pid -ne $window.Pid -or $entry.StartTime -ne $window.StartTime -or
                    ![object]::ReferenceEquals($current,$window.Activity) -or !$current.DetectionAvailable -or
                    $null -eq $current.CurrentCount -or $current.CurrentCount -ne 0 -or
                    $current.PendingRule -ne $window.Rule -or $current.ShutdownDueAt -ne $window.DueAt -or $window.DueAt -gt (Get-Date)
                if($window.EvidenceId){
                    $health=$SharedState.PlayerObservationHealth[$key]
                    $age=((Get-Date)-$window.ObservedAt).TotalSeconds
                    # A queued job must start inside the monitor window. Its
                    # own query can then publish a newer empty observation.
                    $obsolete=$obsolete -or $health.OwnerId -ne $window.EvidenceOwner -or
                        $health.LastPositive -gt $window.ObservedAt -or $SharedState.LatestPlayerCounts[$key] -ne 0 -or
                        $SharedState.LatestPlayers[$key].Count -gt 0 -or $health.Poll.Result -ne 'success' -or
                        (!$queryAttempted -and ($age -lt 0 -or $age -gt 25 -or $health.Poll.RequestId -ne $window.EvidenceId))
                }
            }
            if($obsolete -or -not [object]::ReferenceEquals($currentProfile,$IdlePolicy.Profile) -or [string]$currentProfile.ShutdownIfNoPlayersAfterStartupMinutes -cne $IdlePolicy.StartupMinutes -or [string]$currentProfile.ShutdownIfEmptyAfterLastPlayerLeavesMinutes -cne $IdlePolicy.EmptyMinutes){
                if($OperationContext -and $SharedState.EccOperations.Manager){[void]$SharedState.EccOperations.Manager.Cancel($OperationContext.Id)}
                throw [OperationCanceledException]::new('Idle policy changed; queued idle stop cancelled.')
            }
        }
        # Automatic actions must still have a fresh result after progress and
        # notification callbacks. A failed recheck cannot authorize a restart.
        if($dispatchStarted -and $Source -in 'Idle','Scheduled'){
            $limit=if($receipt.Rechecks){35000}else{15000}
            if($degraded -or !$freshQuery -or $freshQuery.ElapsedMilliseconds -ge $limit){
                throw 'Automatic PZ action paused because player evidence expired or became unavailable.'
            }
        }
        return $currentBinding
    }
    $checkCancel={
        if(($SharedState.AppClosing -and $Source -ne 'EccExit') -or ($SharedState.StopMonitor -and $Source -in 'Idle','Scheduled') -or
           ($OperationContext -and $OperationContext.IsCancellationRequested)){
            throw [OperationCanceledException]::new('PZ lifecycle cancelled before destructive dispatch.')
        }
    }
    $wait={if($WaitStep){& $WaitStep}else{Start-Sleep -Milliseconds 200}}
    $report={param($stage,$completed=-1,$total=0)if($OperationContext){$OperationContext.Report([string]$stage,[long]$completed,[long]$total)}}
    $send={param([string]$command)
        & $checkCancel
        $null=& $validate
        $write=[Ecc.PzCommandWrite]::new($binding.Stdin,$command)
        $receipt.Write='pending';$writeFailure=$null
        $writeClock=[Diagnostics.Stopwatch]::StartNew();$expired=$false;$cancelled=$false;$reportFailed=$false
        try {
        while(-not $write.Join(50)) {
            if(-not $expired -and $writeClock.ElapsedMilliseconds -ge $WriteTimeoutMilliseconds){
                $expired=$true
                Write-EccPzLifecycleEvent $SharedState $key 'Command write timed out; ownership retained until the native write returns.' WARN
                try {& $report 'Waiting for timed-out PZ command write to release'}catch{$reportFailed=$true}
            }
            if(($SharedState.AppClosing -and $Source -ne 'EccExit') -or ($OperationContext -and $OperationContext.IsCancellationRequested)){$cancelled=$true}
        }
        } catch {$writeFailure=$_;throw} finally {
            # Even a stopped pipeline or failed progress callback cannot orphan the
            # native writer thread and release the profile while it can still send.
            try{$write.WaitForRelease();$receipt.Write='returned'}
            catch{$receipt.Write='unconfirmed';$cleanup.Write=$_;if(!$writeFailure){throw}}
        }
        if($cancelled){throw [OperationCanceledException]::new('PZ lifecycle cancelled after its owned command write returned.')}
        if($reportFailed){throw 'PZ command progress reporting failed; native write released and dispatch refused.'}
        if($expired){throw 'PZ command write exceeded its timeout; no lifecycle dispatch authorized.'}
        if($write.ErrorType){throw ('PZ command write failed: '+$write.ErrorType)}
        $null=& $validate
    }
    try {
        & $checkCancel
        $binding=Get-EccPzLifecycleBinding $SharedState $key
        $admission=$Coordinator.Admit($key,[Ecc.PzAction]::$Action,[Ecc.PzActionSource]::$Source,$binding.ProcessId,$binding.StartedUtc)
        if(-not $admission.Accepted){throw $admission.Reason}
        $owner=$admission.Snapshot
        $receipt.Release='pending'
        Write-EccPzLifecycleEvent $SharedState $key ("$Action requested from $Source; exact process/source validated; fresh player query required.")
        & $report 'Querying current PZ players'
        $null=& $validate
        $freshQuery=[Diagnostics.Stopwatch]::StartNew()
        $queryAttempted=$true
        if($QueryFactory){$query=& $QueryFactory $binding $owner.QueryToken}else{$query=[Ecc.PzPlayerQuery]::new($binding.Path,$owner.QueryToken,$binding.ProcessId,$binding.StartedUtc)}
        if($query -isnot [Ecc.PzPlayerQuery]){$query=$null;throw 'PZ query factory did not return the owned native query type.'}
        & $send 'players'
        if(-not $query.ReportSend($owner.QueryToken,$binding.ProcessId,$binding.StartedUtc,$true)){throw $query.Snapshot.Detail}
        while($true) {
            & $checkCancel;$null=& $validate
            $response=$query.Poll($owner.QueryToken,$binding.ProcessId,$binding.StartedUtc)
            if($response.Stage -eq 'Observed'){break}
            if($response.Stage -ne 'Waiting'){throw $response.Detail}
            & $wait
        }
        Write-EccPzQueryOutcome $query observed;$queryPublished=$true
        & $checkCancel;$null=& $validate
        if($Source -eq 'Idle' -and $response.Count -gt 0){
            $receipt.Primary='skipped'
            Write-EccPzLifecycleEvent $SharedState $key 'Idle stop skipped: fresh query found players online; no save, warning or stop was sent.'
            return @{Success=$true;Skipped=$true;Message='Idle stop skipped because players returned.'}
        }
        if(-not $Coordinator.ObservePlayers($key,$owner.Token,$response.QueryToken,$response.ProcessId,$response.ProcessStartedUtcTicks,$response.Count,$true)){throw 'PZ player evidence was rejected by its countdown owner.'}
        Write-EccPzLifecycleEvent $SharedState $key ("Fresh player count=$($response.Count); "+$(if($response.Count -gt 0){'five-minute warning required.'}else{'confirmed empty; safe lifecycle dispatch may proceed.'}))
        $lastStage='';$lastSeconds=-1
        $receipt.Rechecks=0;$receipt.UnknownRechecks=0;$receipt.EarlyEmpty=$false
        while($true) {
            & $checkCancel;$null=& $validate
            $snapshot=$Coordinator.Snapshot($key,$owner.Token)
            if($snapshot.Stage -in @('Failed','Cancelled','Invalidated')){throw $snapshot.Detail}
            $warning=$Coordinator.ClaimWarning($key,$owner.Token,$binding.ProcessId,$binding.StartedUtc)
            if($warning){
                $sent=$false;$warningFailure=$null
                try {
                    $kind=if($Action -eq 'Restart'){'restart'}else{'shutdown'}
                    $notice=if($warning.Seconds -ge 60 -and $warning.Seconds % 60 -eq 0){[string]($warning.Seconds/60)+' minute'+$(if($warning.Seconds -ne 60){'s'}else{''})}else{[string]$warning.Seconds+' second'+$(if($warning.Seconds -ne 1){'s'}else{''})}
                    & $send ('servermsg "[ECC NOTICE] Server '+$kind+' in '+$notice+'. Please secure your belongings."')
                    $sent=$true
                } catch {$warningFailure=$_;throw} finally {
                    try{
                        $accepted=$Coordinator.CompleteWarning($key,$owner.Token,$warning.DeliveryToken,$binding.ProcessId,$binding.StartedUtc,$sent)
                        $receipt.Warning=if($accepted){'accepted'}else{'refused'}
                    }catch{$receipt.Warning='threw';$cleanup.Warning=$_;if(!$warningFailure){throw}}
                }
                if(!$accepted){throw 'PZ warning completion was not accepted. Dispatch refused.'}
                Write-EccPzLifecycleEvent $SharedState $key ("$Action warning sent; remainingSeconds=$($warning.Seconds); skippedThresholds=$($warning.SkippedWarnings).")
            }
            # Poll once per worker visit. A slow query must not block warning
            # thresholds, extend the original deadline or authorize a stop.
            if(!$probe -and $snapshot.Stage -eq 'Countdown'){
                $probeToken=$Coordinator.ClaimRecheck($key,$owner.Token,$binding.ProcessId,$binding.StartedUtc)
            }
            if($probeToken -ne [guid]::Empty){
                $answer=$null;$observed=-1
                try{
                    if(!$probe){
                        $receipt.Rechecks++
                        if($QueryFactory){$probe=& $QueryFactory $binding $probeToken}
                        else{$probe=[Ecc.PzPlayerQuery]::new($binding.Path,$probeToken,$binding.ProcessId,$binding.StartedUtc)}
                        if($probe -isnot [Ecc.PzPlayerQuery]){$probe=$null;throw 'Invalid PZ recheck owner.'}
                        & $send 'players'
                        if(!$probe.ReportSend($probeToken,$binding.ProcessId,$binding.StartedUtc,$true)){throw 'Recheck send refused.'}
                    }
                    $answer=$probe.Poll($probeToken,$binding.ProcessId,$binding.StartedUtc)
                    if($answer.Stage -eq 'Observed' -and $answer.QueryToken -eq $probeToken -and
                       $answer.ProcessId -eq $binding.ProcessId -and $answer.ProcessStartedUtcTicks -eq $binding.StartedUtc){
                        $observed=$answer.Count
                    }
                }catch{
                    if($_.Exception.GetBaseException() -is [OperationCanceledException] -or $receipt.Write -in 'pending','unconfirmed'){throw}
                    # Optional query failure cannot replace the warning policy.
                    # Recheck identity outside this catch before continuing.
                    $answer=$null
                }
                & $checkCancel;$null=& $validate
                if(!$answer -or $answer.Stage -ne 'Waiting' -or $snapshot.RemainingMilliseconds -eq 0){
                    if($probe -and $observed -lt 0){[void]$probe.Cancel($probeToken)}
                    $decision=$Coordinator.FinishRecheck($key,$owner.Token,$probeToken,$binding.ProcessId,$binding.StartedUtc,$observed)
                    Write-EccPzQueryOutcome $probe $(if($observed -ge 0){'observed'}else{'failed'})
                    $probe=$null;$probeToken=[guid]::Empty
                    if($decision -eq 'unknown'){
                        $receipt.UnknownRechecks++
                        if(!$degraded){Write-EccPzLifecycleEvent $SharedState $key 'Player recheck unavailable. Original warning deadline retained.' WARN}
                        $degraded=$true
                    }elseif($decision -eq 'stale'){throw 'PZ countdown ownership changed during recheck.'}
                    else{
                        $freshQuery.Restart()
                        if($degraded){Write-EccPzLifecycleEvent $SharedState $key 'Fresh player rechecks resumed.'}
                        $degraded=$false
                        $receipt.EarlyEmpty=$decision -eq 'empty'
                    }
                }
            }
            & $checkCancel
            if($Coordinator.TryBeginDispatch($key,$owner.Token,$binding.ProcessId,$binding.StartedUtc)){$dispatchStarted=$true;break}
            $snapshot=$Coordinator.Snapshot($key,$owner.Token);$seconds=[long][Math]::Ceiling($snapshot.RemainingMilliseconds/1000.0)
            if($lastStage -ne [string]$snapshot.Stage -or $lastSeconds -ne $seconds){
                & $report ("Waiting for PZ $Action warning deadline ($seconds seconds remaining)") ([Math]::Max(0,300000-$snapshot.RemainingMilliseconds)) 300000
                $lastStage=[string]$snapshot.Stage;$lastSeconds=$seconds
            }
            & $wait
        }
        & $checkCancel;$null=& $validate
        & $report 'Executing validated PZ safe lifecycle action'
        if($receipt.EarlyEmpty){Write-EccPzLifecycleEvent $SharedState $key 'Ending warnings early after two fresh zero-player responses. Safe lifecycle action pending.'}
        Write-EccPzLifecycleEvent $SharedState $key 'Warning policy satisfied; lifecycle handoff claimed. Actual completion remains pending.'
        & $checkCancel;$null=& $validate
        $receipt.Dispatch='attempted'
        $result=& $Dispatch $binding $Action $OperationContext
        if(-not $result -or $result.Success -ne $true){throw 'PZ safe lifecycle adapter did not confirm success.'}
        $receipt.Dispatch='confirmed';$receipt.Terminal='attempted'
        try{$Coordinator.CompleteDispatch($key,$owner.Token,$true);$dispatchCompleted=$true;$receipt.Terminal='returned'}
        catch{$receipt.Terminal='threw';$cleanup.Terminal=$_;throw}
        Write-EccPzLifecycleEvent $SharedState $key "$Action adapter confirmed completion."
        $receipt.Primary='success'
    } catch {
        $primary=$_
        if($_.Exception.GetBaseException() -is [OperationCanceledException]){$queryBoundary='cancelled'}
        $receipt.Primary=if($receipt.Dispatch -eq 'confirmed'){'success'}else{$queryBoundary}
        try{Write-EccPzLifecycleEvent $SharedState $key "$Action worker ended with an error. Adapter state=$($receipt.Dispatch). Check the owned operation result." WARN}catch{}
        throw
    } finally {
        # These are independent observations. A failed terminal call may have
        # committed already. Never replay it or reverse a confirmed dispatch.
        if($probeToken -ne [guid]::Empty){
            try{if($probe){[void]$probe.Cancel($probeToken)}}catch{$cleanup.Recheck=$_}
            try{Write-EccPzQueryOutcome $probe $queryBoundary}catch{}
        }
        if($query){
            try{$receipt.QueryCancel=if($query.Cancel($owner.QueryToken)){'cancelled'}else{'already_terminal'}}
            catch{$receipt.QueryCancel='threw';$cleanup.QueryCancel=$_}
        }
        if($queryAttempted -and -not $queryPublished){try{Write-EccPzQueryOutcome $query $queryBoundary}catch{}}
        if($owner){
            if($receipt.Terminal -eq 'not_attempted'){
                try{
                    if($dispatchStarted){$Coordinator.CompleteDispatch($key,$owner.Token,$false);$receipt.Terminal='returned'}
                    else{$receipt.Terminal=if($Coordinator.Cancel($key,$owner.Token)){'cancelled'}else{'unchanged'}}
                }catch{$receipt.Terminal='threw';$cleanup.Terminal=$_}
            }
            if($receipt.Write -in 'pending','unconfirmed'){$receipt.Release='writer_pending'}
            else{
                try{$receipt.Release=if($Coordinator.Release($key,$owner.Token)){'released'}else{'refused'}}
                catch{$receipt.Release='unconfirmed';$cleanup.Release=$_}
            }
            if($receipt.Release -in 'refused','writer_pending'){$cleanup.Release=[InvalidOperationException]::new('PZ owner retained.')}
        }
        $receipt.CleanupFailures=$cleanup.Count
        try{$SharedState.PzLifecycleLastOutcome=$receipt.Clone()}catch{}
        if($primary -or $cleanup.Count){
            $failure=if($primary){$primary.Exception}else{[InvalidOperationException]::new("PZ adapter state=$($receipt.Dispatch). Cleanup incomplete, release=$($receipt.Release). Inspect ownership before retrying.")}
            try{$failure.Data['Ecc.PzLifecycleOutcome']=$receipt.Clone();$failure.Data['Ecc.PzLifecycleCleanup']=$cleanup}catch{}
            if($cleanup.Count){
                try{Write-EccPzLifecycleEvent $SharedState $key "Lifecycle cleanup incomplete. Dispatch=$($receipt.Dispatch), release=$($receipt.Release). Inspect ownership before retrying." WARN}catch{}
                if(!$primary){throw $failure}
            }
        }
    }
    return $result
}
Export-ModuleMember -Function Initialize-EccPzLifecycleTypes,Get-EccPzLifecycleBinding,Invoke-EccPzLifecycleWorker

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.PzLifecycleWorker' $script:eccImportClock $false}
