# Loaded by the native server worker only. Track the launch entry rather than
# the prefix so a replacement process never inherits a pending idle deadline.
function Test-DesktopFreshRoster($entry,[datetime]$now,[switch]$Display){
    $r=$entry.DesktopRoster
    $age=if($Display){30}else{15}
    return [bool]($r -is [hashtable] -and $r.ContainsKey('Count') -and $entry.StartTime -is [datetime] -and
        $r.Count -is [int] -and $r.Count -ge 0 -and $r.Observed -is [datetime] -and $r.Until -is [datetime] -and
        $r.Observed -ge $entry.StartTime -and $r.Observed -le $now -and $r.Observed -ge $now.AddSeconds(-$age) -and
        $r.Until -gt $now -and (!$entry.DesktopActivityAt -or $r.Observed -gt $entry.DesktopActivityAt) -and
        (!$entry.DesktopGameIdentity -or $r.gameIdentity -ceq $entry.DesktopGameIdentity) -and
        (!$entry.ValheimSample -or $entry.ValheimSample.Until -le $now))
}

function Assert-EmptyRoster($entry,$expected){
    $now=[datetime]::UtcNow
    $roster=$entry.DesktopRoster
    if($entry.DesktopReadyConfirmed -isnot [bool] -or !$entry.DesktopReadyConfirmed -or
       !(Test-DesktopFreshRoster $entry $now) -or $roster.Count -ne 0 -or
       ([datetimeoffset]$roster.Observed).ToUnixTimeMilliseconds() -ne $expected){
        Refuse 'The last-player shutdown needs a fresh confirmed empty roster for this launch. No stop was sent.'
    }
}

function Assert-DesktopAutomaticRoster($key,$entry,$request){
    if(!$entry -or ![object]::ReferenceEquals($entry,$state.RunningServers[$key]) -or
       $entry.DesktopReadyConfirmed -isnot [bool] -or !$entry.DesktopReadyConfirmed -or
       !(Test-DesktopFreshRoster $entry ([datetime]::UtcNow)) -or
       ([datetimeoffset]$entry.DesktopRoster.Observed).ToUnixTimeMilliseconds() -ne $request.emptyObserved -or
       ($state.Profiles[$key].KnownGame -eq 'Hytale' -and !(Test-EccHytaleJoinable $state $key))){
        Refuse 'Automatic shutdown paused. Verify readiness and refresh the complete roster for this launch.'
    }
    if($request.requireEmpty){Assert-EmptyRoster $entry $request.emptyObserved}
}

function Add-DesktopPlayerStatus($row,$entry){
    $idle=$entry.DesktopIdle
    if(!$idle){return}
    $row.idleState=$idle.status
    if($idle.due){$row.idleDue=([datetimeoffset]$idle.due).ToUnixTimeMilliseconds()}
}

function Set-DesktopIdleResult($idle,$status,$reason,$due=$null){
    $changed=$idle.status -ne $status -or $idle.due -ne $due
    if($idle.game -eq 'Hytale' -and $status -in 'Unavailable','Unknown'){
        $nowUtc=[datetime]::UtcNow
        if($status -eq 'Unavailable'){
            $changed=!$idle.warnUntil -or $idle.warnUntil -le $nowUtc
            if($changed){$idle.warnUntil=$nowUtc.AddMinutes(2)}
        }else{$changed=$changed -and (!$idle.warnUntil -or $idle.warnUntil -le $nowUtc)}
    }
    $idle.status=$status
    $idle.due=$due
    return @{stop=$status -eq 'Due';reason=$reason;state=$status;changed=$changed}
}

function Test-DesktopRosterContinuity($key,$entry,$now){
    if(!$script:desktopRosters){return $false}
    $probe=$script:desktopRosters[$key]
    return $probe.priorUntil -gt $now -and $probe.until -gt $now -and !$probe.invalid -and
        [object]::ReferenceEquals($probe.launch,$entry)
}

function Invoke-DesktopPlayerPolicy($key,[datetime]$now=[datetime]::UtcNow){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $entry=$state.RunningServers[$key]
    $profile=$state.Profiles[$key]
    if(!$entry -or !$profile){return @{stop=$false;changed=$false;state='Offline';reason='Server is offline.'}}
    if(!$entry.DesktopIdle){
        $limits=& $manager {
            param($p)
            @{
                first=_GetProfileIdleTimeoutMinutes $p ShutdownIfNoPlayersAfterStartupMinutes
                empty=_GetProfileIdleTimeoutMinutes $p ShutdownIfEmptyAfterLastPlayerLeavesMinutes
                game=_GetProfileKnownGame $p
            }
        } $profile
        $entry.DesktopIdle=@{first=$limits.first;empty=$limits.empty;game=$limits.game;status='Disabled';next=[datetime]::MinValue}
    }
    $idle=$entry.DesktopIdle
    $drain=$entry.DesktopRoutine.Waiting -eq $true -or $entry.DesktopRoutine.CheckOccupancy -eq $true
    if($idle.game -eq 'Hytale' -and $state.DesktopTrackLaunch -and !(Test-EccHytaleJoinable $state $key)){
        $idle.emptySince=$null
        $idle.pending=$false
        $entry.DesktopRoster=$null
        return Set-DesktopIdleResult $idle Authenticating 'Waiting for Hytale server authentication before starting idle timers.'
    }
    if(!$drain -and !$idle.first -and !$idle.empty){
        return Set-DesktopIdleResult $idle Disabled 'Idle timers are disabled.'
    }
    if($profile.EccDesktop.protocol -eq 'Disabled' -or $idle.game -notin 'Minecraft','Hytale','ProjectZomboid','7DaysToDie','Satisfactory','Palworld'){
        return Set-DesktopIdleResult $idle Unavailable 'Idle actions paused. No supported player connection is enabled.'
    }
    if($idle.cooldown -and $now -lt $idle.cooldown){
        return Set-DesktopIdleResult $idle Waiting 'Waiting before checking a previous stop request again.'
    }
    if($drain -and !$idle.draining){$idle.next=$now}
    $idle.draining=$drain
    # A manual refresh may have observed players since the last timer tick.
    # A gap in trustworthy observations breaks an after-leave countdown.
    $prior=$entry.DesktopRoster
    if($prior -and $prior.Observed -is [datetime] -and $prior.Observed -ge $entry.StartTime -and
       $prior.Observed -le $now -and $prior.Count -is [int] -and $prior.Count -gt 0){
        $idle.seen=$true
        $idle.emptySince=$null
    }
    if((!$prior -or $prior.Until -le $now) -and !(Test-DesktopRosterContinuity $key $entry $now)){$idle.emptySince=$null}
    if($now -ge $idle.next){
        $idle.next=$now.AddSeconds(15)
        try{
            $request=@{pid=[int]$entry.Pid;started=([datetimeoffset]$entry.StartTime).ToUnixTimeMilliseconds()}
            $result=Get-DesktopPlayers $key $request
            # A synchronous query may have started after the tick timestamp.
            $finished=[datetime]::UtcNow
            if($finished -gt $now){$now=$finished}
            if($result.pending){
                # Consume a pending STDIN reply next tick, without resending.
                if(!$idle.pending){$idle.pending=$now}
                if(($now-$idle.pending).TotalSeconds -lt 6){$idle.next=$now.AddSeconds(2)}
                else{
                    $idle.pending=$null
                    $entry.DesktopRoster=$null
                    $script:desktopRosters.Remove($key)
                    if($idle.game -eq 'Hytale'){
                        $idle.emptySince=$null
                        return Set-DesktopIdleResult $idle Unavailable "Idle shutdown paused. $($entry.DesktopWhoNote)"
                    }
                }
            }else{
                $idle.pending=$null
                if($entry.DesktopRoster){$entry.DesktopRoster.Names=@($result.players)}
            }
        }catch{
            $idle.pending=$null
            $entry.DesktopRoster=$null
            $idle.emptySince=$null
            if($idle.game -eq 'Hytale'){
                $reason='Hytale who failed. Check STDIN and the active server log. Idle shutdown paused.'
                if($_.Exception.Message -match '^Hytale who (?:expired|paused|interrupted)\. '){$reason=$_.Exception.Message}
                return Set-DesktopIdleResult $idle Unavailable $reason
            }
            if($idle.game -eq 'Palworld'){
                $reason='Palworld roster refresh failed. Check the running process and REST settings.'
                if($_.Exception -is [IO.InvalidDataException]){$reason=$_.Exception.Message}
                return Set-DesktopIdleResult $idle Unavailable "$reason Idle actions paused until a complete roster is available."
            }
            return Set-DesktopIdleResult $idle Unavailable 'Player refresh failed. Idle actions paused until a complete roster is available.'
        }
    }
    $roster=$entry.DesktopRoster
    if(!$roster -and (Test-DesktopRosterContinuity $key $entry $now)){
        # A normal two-tick poll should not log two status changes each cycle.
        return @{stop=$false;changed=$false;state='Confirming';reason='Waiting for a complete player refresh. Idle shutdown paused.'}
    }
    # Replies are dated at dispatch. A late reply to a pre-visit query
    # cannot restart the clock, even if it arrives after the departure.
    if(![object]::ReferenceEquals($entry,$state.RunningServers[$key]) -or !(Test-DesktopFreshRoster $entry $now -Display)){
        $idle.emptySince=$null
        if($idle.game -eq 'Hytale'){
            return Set-DesktopIdleResult $idle Unknown 'Idle shutdown paused until Hytale who confirms all world counts. Check STDIN and Live Logs.'
        }
        return Set-DesktopIdleResult $idle Unknown 'Waiting for a fresh player count. Unknown occupancy cannot trigger a stop.'
    }
    if($roster.Count -gt 0){
        $idle.seen=$true
        $idle.emptySince=$null
        return Set-DesktopIdleResult $idle Occupied 'Online players confirmed. Empty-server countdown cancelled.'
    }
    if(!$idle.emptySince){$idle.emptySince=$roster.Observed}
    if($idle.seen){
        if(!$idle.empty){return Set-DesktopIdleResult $idle Empty 'Server empty. After-leave timeout disabled.'}
        $due=$idle.emptySince.AddMinutes($idle.empty)
        $reason='The server remained empty after the last observed player left.'
    }else{
        if(!$idle.first){return Set-DesktopIdleResult $idle Empty 'Waiting for the first player. Startup timeout disabled.'}
        $since=([datetime]$entry.StartTime).ToUniversalTime()
        if($idle.game -in '7DaysToDie','Hytale'){$since=$idle.emptySince}
        if(!$entry.DesktopVisit -or !$idle.startupDue){$idle.startupDue=$since.AddMinutes($idle.first)}
        $due=$idle.startupDue
        $reason='No player was observed during the startup timeout.'
        if($entry.DesktopVisit){
            # Log activity can only delay or cancel a startup stop. It never
            # enables a disabled timer or counts as a confirmed player poll.
            if(!$idle.empty){return Set-DesktopIdleResult $idle Empty 'Player activity observed. After-leave timeout disabled.'}
            $afterLeave=$idle.emptySince.AddMinutes($idle.empty)
            if($afterLeave -gt $due){$due=$afterLeave}
            $reason='The server remained empty after the last observed visit.'
        }
    }
    if($now -lt $due){return Set-DesktopIdleResult $idle Countdown 'Empty server confirmed. Idle shutdown countdown active.' $due}
    # Never use a cached zero from before the deadline. Require a second
    # distinct empty observation even if the first comes after the timeout.
    if($roster.Observed -lt $due -or $roster.Observed -le $idle.emptySince -or
       !(Test-DesktopFreshRoster $entry $now) -or $idle.pending -or !$entry.DesktopReadyConfirmed){
        if(!$idle.pending){$idle.next=$now}
        return Set-DesktopIdleResult $idle Confirming 'Idle deadline reached. Waiting for another confirmed empty roster.' $due
    }
    $idle.cooldown=$now.AddMinutes(1)
    $idle.emptySince=$null
    return Set-DesktopIdleResult $idle Due $reason $due

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopPlayerPolicy' $eccSpan $eccFailed}
    }
}
