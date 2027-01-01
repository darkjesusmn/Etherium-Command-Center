# Runs only on the serialized desktop server worker, never in the WebView.
# Store timers on the owned process entry so a replacement starts a new cycle.
function Write-DesktopRoutineNotice($Key,$Level,$Text) {
    $script:launcherChecks.Add(@{prefix=$Key;level=$Level;text=$Text})
}

function Add-DesktopRoutineStatus($Key,$Row) {
    $plan=$state.RunningServers[$Key].DesktopRoutine
    if(!$plan){return}
    if($plan.SaveAt){$Row.nextSave=([DateTimeOffset]$plan.SaveAt).ToUnixTimeMilliseconds()}
    if($plan.RestartAt -and !$plan.Reserved){
        $Row.nextRestart=([DateTimeOffset]$plan.RestartAt).ToUnixTimeMilliseconds()
        $Row.restartWaiting=[bool]$plan.Waiting
    }
}

function Complete-DesktopRoutine($Key,[bool]$Succeeded) {
    # Never retry a lifecycle request with an ambiguous outcome. A successful
    # launch has its own new entry and a fresh schedule on the following tick.
    if(!$Succeeded){
        Write-DesktopRoutineNotice $Key ERROR 'Interval restart was not confirmed. Review Server Control before retrying manually.'
    }
}

function Get-DesktopRoutineTime { [datetime]::UtcNow }

function Test-DesktopWarningOwner($Key,$Entry,$Warnings){
    $job=$state.PriorityLaunchJobs[$Key+':Server']
    return [bool]($Warnings -and $Warnings.Owner -and $Warnings.Identity -and
        [object]::ReferenceEquals($state.RunningServers[$Key],$Entry) -and
        [object]::ReferenceEquals($job.Owner,$Warnings.Owner) -and $job.Owner.Generation -ceq $Warnings.Generation -and
        [object]::ReferenceEquals($state.Profiles[$Key],$Warnings.Profile) -and
        $state.Profiles[$Key].KnownGame -eq 'ProjectZomboid' -and
        $Entry.DesktopRevision -ceq $Warnings.Revision -and $Entry.DesktopGameIdentity -ceq $Warnings.Identity -and
        $Entry.Pid -eq $Warnings.ProcessId -and $Entry.StartTime -eq $Warnings.Started -and
        $Entry.DesktopReadyConfirmed -is [bool] -and $Entry.DesktopReadyConfirmed -and
        !$Entry.ShutdownIssue -and !$Entry.DesktopRoleView.Pending -and !$state.AppClosing -and
        $state.Settings.ScheduledRestartEnabled -eq $true -and $state.Settings.RestartVersion -eq $Warnings.Version -and
        $Warnings.Profile.ScheduledRestartEnabled -ne $false -and $Warnings.Profile.EccDesktop.auto -ne $false -and
        [bool]$Warnings.Profile.EccDesktop.drain -eq $Warnings.Drain)
}

function Test-DesktopRoutineWarnings($Key,$Entry,[datetime]$Now=(Get-DesktopRoutineTime)){
    $plan=$Entry.DesktopRoutine
    $w=$plan.Warnings
    # An elapsed deadline alone cannot authorize a restart with players online.
    return [bool]($w -and !$w.Drain -and $w.Confirmed -eq 17 -and $plan.RestartAt -eq $w.Due -and
        $Now -ge $w.Due -and $Now -lt $w.Due.AddSeconds(2) -and (Test-DesktopWarningOwner $Key $Entry $w))
}

function Invoke-DesktopPzWarnings($Key,$Entry,[datetime]$Now){
    $plan=$Entry.DesktopRoutine
    $profile=$state.Profiles[$Key]
    if(!$plan.Warnings){
        $owner=$state.PriorityLaunchJobs[$Key+':Server'].Owner
        $plan.Warnings=@{Due=$plan.RestartAt;Identity=$Entry.DesktopGameIdentity;Owner=$owner;Generation=$owner.Generation
            Started=$Entry.StartTime;ProcessId=$Entry.Pid;Revision=$Entry.DesktopRevision;Profile=$profile;Confirmed=0
            Version=$state.Settings.RestartVersion;Drain=[bool]$profile.EccDesktop.drain}
    }
    $w=$plan.Warnings
    $left=($w.Due-$Now).TotalSeconds
    # Poll before the deadline even where both idle timers are disabled.
    $plan.CheckOccupancy=$left -gt 0 -and $left -le 9
    if($left -le 0){return}
    $second=0
    # Preserve earlier reminders. A custom warning inside the final five
    # minutes already has its own slot and must not send a second message.
    $earlier=if($profile.EccDesktop.useIntervals -eq $true){
        if($profile.EccDesktop.warning -gt 5){[int]$profile.EccDesktop.warning*60}
    }else{3600,1800,900,600}
    $slots=@($earlier|Where-Object {$_ -and $_ -lt $plan.Interval*60})+@(300,240,180,120,60,30,20,10,9,8,7,6,5,4,3,2,1,0)
    foreach($threshold in $slots){
        if($left -gt $threshold){
            $next=([datetimeoffset]$w.Due.AddSeconds(-$threshold)).ToUnixTimeMilliseconds()
            if($reply -is [Collections.IDictionary] -and (!$reply.routineDue -or $reply.routineDue -gt $next)){$reply.routineDue=$next}
            break
        }
        if($left -gt ($threshold-1)){$second=$threshold}
    }
    if(!$second){return}
    # Reserve the exact slot before any external call. Even a lost reply cannot
    # cause another chat message on the next tick or after disable/re-enable.
    if(!$plan.PzSent){$plan.PzSent=@{}}
    $slot="$($w.Due.Ticks)/$second"
    if($plan.PzSent[$slot]){return}
    $plan.PzSent[$slot]=$true
    $amount=if($second -ge 60){$second/60}else{$second}
    $unit=if($second -ge 60){'minute'}else{'second'}
    if($amount -ne 1){$unit+='s'}
    $message="Scheduled restart in $amount $unit."
    if($w.Drain){$message+=' ECC will wait for the server to empty.'}
    try{
        Assert-DesktopScheduleProfile @{prefix=$Key;profileRevision=$w.Revision}
        $row=@(Snapshot | Where-Object prefix -ceq $Key)
        if($row.Count -ne 1 -or !$row[0].online -or $row[0].unknown -or $row[0].shutdown -or $row[0].launcherPending -or
           $row[0].gameIdentity -cne $w.Identity -or $row[0].pid -ne $w.ProcessId -or
           $row[0].started -ne ([datetimeoffset]$w.Started).ToUnixTimeMilliseconds() -or
           !(Test-DesktopWarningOwner $Key $Entry $w)){throw 'Changed warning target.'}
        $at=$w.Due.AddSeconds(-$second)
        $before=Get-DesktopRoutineTime
        if($before -lt $at -or $before -ge $at.AddSeconds(1)){throw 'Missed warning.'}
        $sent=Send-DesktopServerMessage $Key @{mode='chat';text=$message;prefix=$Key;gameIdentity=$w.Identity}
        $after=Get-DesktopRoutineTime
        if($sent.outcome -cne 'adapter_returned' -or $after -lt $before -or $after -ge $at.AddSeconds(1) -or
           !(Test-DesktopWarningOwner $Key $Entry $w)){throw 'Unconfirmed warning.'}
        if($second -le 300){$w.Confirmed++}
        Write-DesktopRoutineNotice $Key INFO $message
        Add-DesktopDiscordNotice $Key $Entry 'RestartWarning' $message
    }catch{
        $detail='In-game restart warning was not confirmed in time.'
        if($second -le 300){$detail+=' ECC will wait for an empty server.'}
        Write-DesktopRoutineNotice $Key WARN $detail
    }
}

function Invoke-DesktopRoutine($Key,[datetime]$Now=(Get-DesktopRoutineTime)) {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $entry=$state.RunningServers[$Key]
    $p=$state.Profiles[$Key]
    if(!$entry -or !$entry.StartTime -or !$entry.DesktopRevision -or !$p){return}
    $settings=$state.Settings
    $desktop=$p.EccDesktop
    $started=([datetime]$entry.StartTime).ToUniversalTime()
    if(!$entry.DesktopRoutine){
        $entry.DesktopRoutine=@{LastSave=$started;Sent=@{};Waiting=$false;Reserved=$false}
    }
    $plan=$entry.DesktopRoutine
    $overrides=$desktop.useIntervals -is [bool] -and $desktop.useIntervals
    $saveMin=0
    $restartMin=0
    if($settings.AutoSaveEnabled -is [bool] -and $settings.AutoSaveEnabled -and
       ($null -eq $p.AutoSaveEnabled -or $p.AutoSaveEnabled -eq $true) -and
       $p.KnownGame -notin 'Valheim','Satisfactory' -and $p.SaveMethod -in 'stdin','rest'){
        $saveMin=if($overrides){[int]$desktop.save}elseif($p.AutoSaveIntervalMinutes){[int]$p.AutoSaveIntervalMinutes}else{[int]$settings.AutoSaveIntervalMinutes}
    }
    if($settings.ScheduledRestartEnabled -is [bool] -and $settings.ScheduledRestartEnabled -and
       ($null -eq $p.ScheduledRestartEnabled -or $p.ScheduledRestartEnabled -eq $true) -and
       ($null -eq $desktop.auto -or $desktop.auto -eq $true) -and [double]$settings.ScheduledRestartHours -gt 0){
        $restartMin=if($overrides){[int]$desktop.restart}else{[double]$settings.ScheduledRestartHours * 60}
    }
    $plan.SaveAt=if($saveMin -ge 1){$plan.LastSave.AddMinutes($saveMin)}
    if($restartMin -lt 0){$restartMin=0}
    $pz=$p.KnownGame -eq 'ProjectZomboid'
    if($plan.Interval -ne $restartMin -or ($pz -and $plan.Warnings -and
       ($plan.Warnings.Version -ne $settings.RestartVersion -or $plan.Warnings.Drain -ne [bool]$desktop.drain))){
        $plan.Warnings=$null
        $plan.CheckOccupancy=$false
        $plan.Interval=$restartMin
        $plan.Sent=@{}
        $plan.Waiting=$false
        $plan.RestartAt=if($restartMin){$started.AddMinutes($restartMin)}
    }
    if($plan.Reserved){return}
    $warn=0
    if($plan.RestartAt){
        if($pz){Invoke-DesktopPzWarnings $Key $entry $Now}
        $left=[int][math]::Ceiling(($plan.RestartAt-$Now).TotalMinutes)
        if($left -le 0){
            $emptyOnly=$desktop.drain -or ($pz -and !(Test-DesktopRoutineWarnings $Key $entry $Now))
            if($emptyOnly -or $plan.Waiting -or !(Test-DesktopFreshRoster $entry $Now)){
                if(!$plan.Waiting){
                    $plan.Waiting=$true
                    $plan.WaitSince=$Now
                    Write-DesktopRoutineNotice $Key INFO 'Restart due. Waiting for a complete player count that meets the restart settings.'
                }
                $roster=$entry.DesktopRoster
                if((Test-DesktopFreshRoster $entry $Now) -and $roster.Observed -ge $plan.WaitSince -and
                   (!$emptyOnly -or $roster.Count -eq 0)){$plan.Waiting=$false}
            }
            if(!$plan.Waiting){
                $plan.Reserved=$true
                Write-DesktopRoutineNotice $Key INFO 'Interval restart due. Checking the saved profile and owned server before restarting.'
                return 'Restart'
            }
        }elseif(!$pz -and !$plan.Sent.ContainsKey($left) -and $left -lt $restartMin){
            # Classic thresholds. A late tick only reports the current minute.
            if(($overrides -and $left -eq $desktop.warning) -or (!$overrides -and $left -in 60,30,15,10,5,2,1)){
                $plan.Sent[$left]=$true
                $warn=$left
            }
        }
    }
    $saveDue=$plan.SaveAt -and $Now -ge $plan.SaveAt
    if(!$saveDue -and !$warn){return}
    # Reserve before dispatch, including uncertain responses and stale profiles.
    if($saveDue){$plan.LastSave=$Now;$plan.SaveAt=$Now.AddMinutes($saveMin)}
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try{
        Assert-DesktopScheduleProfile @{prefix=$Key;profileRevision=$entry.DesktopRevision}
        $owner=$state.PriorityLaunchJobs[$Key+':Server'].Owner
        if(!$owner){throw 'No owned process.'}
        if($warn){
            $unit=if($warn -eq 1){'minute'}else{'minutes'}
            $message="Scheduled restart in $warn $unit."
            if($desktop.drain){$message+=' ECC will wait for the server to empty.'}
            Write-DesktopRoutineNotice $Key INFO $message
            Add-DesktopDiscordNotice $Key $entry 'RestartWarning' $message
            try{[void](Send-DesktopServerMessage $Key @{mode='chat';text=$message})}
            catch{Write-DesktopRoutineNotice $Key WARN 'In-game restart warning was not confirmed. Check the chat connection.'}
        }
        if($saveDue){
            if($p.SaveMethod -eq 'rest'){Assert-DesktopListener $owner $p Rest 8212}
            elseif(!$state.StdinHandles[$Key] -or ![object]::ReferenceEquals($state.StdinHandles[$Key],$owner.StandardInput)){
                throw 'No owned console.'
            }
            $saved=& $manager {param($prefix,$profile) _ExecuteSave -Prefix $prefix -Profile $profile} $Key $p
            if($saved -isnot [bool] -or !$saved){throw 'Unconfirmed save.'}
            Write-DesktopRoutineNotice $Key INFO 'Automatic save request acknowledged. Disk persistence is unverified.'
        }
    }catch{
        Write-DesktopRoutineNotice $Key ERROR 'Automatic maintenance was not confirmed. Check the profile revision, owned process and command transport.'
    }finally{
        Write-DesktopRoutineNotice $Key PERF ("Automatic maintenance took {0} ms." -f $clock.ElapsedMilliseconds)
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopRoutine' $eccSpan $eccFailed}
    }
}
