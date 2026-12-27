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

function Invoke-DesktopRoutine($Key,[datetime]$Now=[datetime]::UtcNow) {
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
    if($plan.Interval -ne $restartMin){
        $plan.Interval=$restartMin
        $plan.Sent=@{}
        $plan.Waiting=$false
        $plan.RestartAt=if($restartMin){$started.AddMinutes($restartMin)}
    }
    if($plan.Reserved){return}
    $warn=0
    if($plan.RestartAt){
        $left=[int][math]::Ceiling(($plan.RestartAt-$Now).TotalMinutes)
        if($left -le 0){
            if($desktop.drain){
                if(!$plan.Waiting){
                    $plan.Waiting=$true
                    $plan.WaitSince=$Now
                    Write-DesktopRoutineNotice $Key INFO 'Restart due. Waiting for a fresh observation confirming no online players.'
                }
                $roster=$entry.DesktopRoster
                if($roster -and $roster.Observed -ge $plan.WaitSince -and $roster.Until -gt $Now -and
                   $null -ne $roster.Count -and $roster.Count -eq 0){$plan.Waiting=$false}
            }
            if(!$plan.Waiting){
                $plan.Reserved=$true
                Write-DesktopRoutineNotice $Key INFO 'Interval restart due. Checking the saved profile and owned server before restarting.'
                return 'Restart'
            }
        }elseif(!$plan.Sent.ContainsKey($left) -and $left -lt $restartMin){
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

    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopRoutine' $eccSpan $eccFailed}
    }
}
