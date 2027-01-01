# Session-local crash recovery. Only a verified native job exit can arm a timer.
# The worker serializes this with manual, Discord and scheduled actions.
$script:crashWatches=@{}
function Register-DesktopCrashWatch($key,$revision){
    $p=$state.Profiles[$key]
    $script:crashWatches.Remove($key)
    if(!$revision -or !$p -or ($null -ne $p.EnableAutoRestart -and ($p.EnableAutoRestart -isnot [bool] -or !$p.EnableAutoRestart))){return}
    $script:crashWatches[$key]=@{Revision=$revision;Profile=$p;Pending=$null}
}
function Suspend-DesktopCrashWatch($key){
    # A failed stop can still make the game exit later. Do not race that intent.
    $script:crashWatches.Remove($key)
}
function Set-DesktopConsoleStopIntent($key,[string]$command,$profile){
    $watch=$script:crashWatches[$key]
    if(!$watch -or $watch.Pending){return}
    $stop=([string]$profile.StdinStopCommand).Trim().TrimStart('/').TrimStart()
    $seconds=0
    if($command -match '^(?:server\.)?shutdown\s+([0-9]{1,6})(?:\s+.*)?$'){
        $seconds=[int]$Matches[1]
    }elseif($command -notmatch '^(?:stop|quit|exit|doexit|(?:server\.)?shutdown)$' -and (!$stop -or $command -ne $stop)){
        return
    }
    # A successful transport does not guarantee acceptance by the game.
    # Follow Classic's two-minute intent window after any explicit countdown.
    $watch.StopUntil=[datetime]::UtcNow.AddSeconds($seconds+120)
    Write-DesktopCrashNotice $key 'INFO' 'Console shutdown delivered. An expected exit will not trigger crash recovery.'
}
function Write-DesktopCrashNotice($key,$level,$text){
    [void]$script:launcherChecks.Add(@{prefix=$key;level=$level;text=$text})
}
function Set-DesktopCrashExit($key,[switch]$Retry){
    $watch=$script:crashWatches[$key]
    if(!$watch -or $watch.Pending){return}
    if($watch.StopUntil -and [datetime]::UtcNow -le $watch.StopUntil){
        Suspend-DesktopCrashWatch $key
        return
    }
    $profile=$watch.Profile
    if($state.ShutdownFlags[$key] -or $state.AppClosing -or $state.StopMonitor -or
        $state.RunningServers[$key] -or $state.PriorityLaunchJobs[$key+':Server'] -or
        ![object]::ReferenceEquals($state.Profiles[$key],$profile)){
        Suspend-DesktopCrashWatch $key
        return
    }
    try{
        # Use Classic's local calendar-hour counter, defaults, and timer builder.
        # Launch through Desktop's guarded path so profile revision, file lock,
        # launcher integrity, log readers and process identity are all rechecked.
        $bucket=$key+'_'+(Get-Date).ToString('yyyyMMddHH')
        $count=[int]$state.RestartCounters[$bucket]
        $limit=if($null -eq $profile.MaxRestartsPerHour){5}else{[int]$profile.MaxRestartsPerHour}
        if($count -ge $limit){
            Suspend-DesktopCrashWatch $key
            Write-DesktopCrashNotice $key 'ERROR' "Automatic recovery stopped. The hourly limit is $limit. Review server logs before starting manually."
            return
        }
        $delay=if($Retry){15}elseif($null -eq $profile.RestartDelaySeconds){10}else{[int]$profile.RestartDelaySeconds}
        $timer=& $manager {param($seconds,$n,$cap) _NewPendingAutoRestart $seconds $n $cap 'not_observed'} $delay ($count+1) $limit
        $state.RestartCounters[$bucket]=$timer.Attempt
        $watch.Pending=$timer
        $reason=if($Retry){'Restart failed.'}else{'An owned server exited unexpectedly.'}
        Write-DesktopCrashNotice $key 'WARN' "$reason Automatic restart in $($timer.DelaySeconds) seconds, attempt $($timer.Attempt) of $limit this hour."
    }catch{
        Suspend-DesktopCrashWatch $key
        Write-DesktopCrashNotice $key 'ERROR' 'Automatic recovery could not be scheduled. Check the restart delay and hourly limit.'
    }
}
function Get-DesktopPendingRestarts {
    foreach($key in $script:crashWatches.Keys){
        $pending=$script:crashWatches[$key].Pending
        if($pending){@{prefix=$key;due=([DateTimeOffset]$pending.DueAt).ToUnixTimeMilliseconds()}}
    }
}
function Invoke-DesktopCrashTick {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($state.AppClosing -or $state.StopMonitor -or $state.FailedPriorityLaunches.Count){return}
    $now=Get-Date
    $candidate=$null
    foreach($key in @($script:crashWatches.Keys)){
        $watch=$script:crashWatches[$key]
        if(!$watch.Pending -or $watch.Pending.DueAt -gt $now){continue}
        if(![object]::ReferenceEquals($state.Profiles[$key],$watch.Profile) -or
            ($null -ne $watch.Profile.EnableAutoRestart -and ($watch.Profile.EnableAutoRestart -isnot [bool] -or !$watch.Profile.EnableAutoRestart))){
            Suspend-DesktopCrashWatch $key
            Write-DesktopCrashNotice $key 'WARN' 'Automatic restart cancelled because the profile or restart policy changed.'
            continue
        }
        if($state.ShutdownFlags[$key] -or $state.PriorityLaunchJobs[$key+':Fika']){continue}
        if($state.RunningServers[$key] -or $state.PriorityLaunchJobs[$key+':Server']){
            Suspend-DesktopCrashWatch $key
            Write-DesktopCrashNotice $key 'WARN' 'Automatic restart cancelled because an existing process is registered.'
            continue
        }
        if(!$candidate -or $watch.Pending.DueAt -lt $script:crashWatches[$candidate].Pending.DueAt){$candidate=$key}
    }
    if(!$candidate){return}
    $key=$candidate
    $watch=$script:crashWatches[$key]
    Suspend-DesktopCrashWatch $key
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try{
        Invoke-GuardedServerAction @{action='Start';prefix=$key;profileRevision=$watch.Revision}
        Write-DesktopCrashNotice $key 'INFO' "Automatic restart verified in $($clock.ElapsedMilliseconds) ms."
    }catch{
        $blocked=$state.RunningServers[$key] -or $state.PriorityLaunchJobs[$key+':Server'] -or $state.FailedPriorityLaunches.Count
        if($blocked -or $_.Exception.Message -in 'Profile changed. Reload it before launching.','Saved profile not found.','A matching process already exists outside this session. ECC did not take ownership.'){
            Write-DesktopCrashNotice $key 'ERROR' "Recovery stopped after $($clock.ElapsedMilliseconds) ms. Check the saved profile and process ownership before starting manually."
            return
        }
        # Failed startup may have reloaded the same revision into a fresh object.
        $watch.Pending=$null
        $watch.Profile=$state.Profiles[$key]
        $script:crashWatches[$key]=$watch
        Set-DesktopCrashExit $key -Retry
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopCrashTick' $eccSpan $eccFailed}
    }
}
