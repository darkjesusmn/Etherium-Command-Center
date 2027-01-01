# Runs only on the host timer, in the server owner's serialized runspace.
. (Join-Path $PSScriptRoot CrashPolicy.ps1)
. (Join-Path $PSScriptRoot PlayerPolicy.ps1)
. (Join-Path $PSScriptRoot RoutinePolicy.ps1)
function Invoke-DesktopAutomation($settings){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $state.Settings=@{
        AutoSaveEnabled=($settings.save -eq $true)
        AutoSaveIntervalMinutes=[int]$settings.minutes
        ScheduledRestartEnabled=($settings.restart -eq $true)
        ScheduledRestartHours=[double]$settings.hours
        RestartVersion=$settings.restartVersion
    }
    $rows=@(Snapshot)
    foreach($row in $rows){
        $key=$row.prefix
        if($row.unknown -or $row.shutdown -or $row.launcherPending -or !$row.online){continue}
        $entry=$state.RunningServers[$key]
        if(!$entry -or !$entry.DesktopRevision){continue}
        $policyStep='players'
        try{
            $clock=[Diagnostics.Stopwatch]::StartNew()
            $idle=Invoke-DesktopPlayerPolicy $key
            if($clock.ElapsedMilliseconds -gt 200){
                $script:launcherChecks.Add(@{prefix=$key;level='PERF';text="Player check took $($clock.ElapsedMilliseconds) ms."})
            }
            if($idle.changed){
                $script:launcherChecks.Add(@{prefix=$key;level=$(if($idle.state -eq 'Unavailable'){'WARN'}else{'INFO'});text=$idle.reason})
            }
            $policyStep='schedule'
            if(![object]::ReferenceEquals($entry,$state.RunningServers[$key]) -or
               ($row.gameIdentity -and $row.gameIdentity -cne $entry.DesktopGameIdentity)){continue}
            $kind=if($idle.stop){'Stop'}else{Invoke-DesktopRoutine -Key $key}
            if($kind -notin 'Stop','Restart'){
                # A clean poll ends this incident even when no action is due.
                $entry.DesktopPolicyError=$false
                continue
            }
            $policyStep='profile'
            # A slow profile read must not transfer an idle decision to a
            # replacement process or extend the lifetime of an empty roster.
            $decision=@{pid=$row.pid;started=$row.started;gameIdentity=$row.gameIdentity;requireEmpty=($idle.stop -or
                ($kind -eq 'Restart' -and $state.Profiles -and $state.Profiles[$key].EccDesktop.drain))}
            if($entry.DesktopRoster.Observed){
                $decision.observed=([datetimeoffset]$entry.DesktopRoster.Observed).ToUnixTimeMilliseconds()
            }
            Assert-DesktopScheduleProfile @{prefix=$key;profileRevision=$entry.DesktopRevision}
            if(![object]::ReferenceEquals($entry,$state.RunningServers[$key])){throw 'Automatic server target changed.'}
            if($kind -eq 'Restart' -and $state.Profiles -and $state.Profiles[$key].KnownGame -eq 'ProjectZomboid'){
                $decision.pzWarnings=Test-DesktopRoutineWarnings $key $entry
                if(!$decision.pzWarnings){$decision.requireEmpty=$true}
            }
            $success=$false
            $policyStep='dispatch'
            try{
                Invoke-ScheduledServerAction @{kind=$kind;prefix=$key;profileRevision=$entry.DesktopRevision} $decision
                $success=$true
                if(!$reply.deferred){
                    $script:launcherChecks.Add(@{prefix=$key;level='INFO';text="Automatic $kind confirmed by Server Control."})
                }
            }finally{
                if($kind -eq 'Restart'){
                    if($success){$policyStep='completion'}
                    Complete-DesktopRoutine -Key $key -Succeeded $success
                }
            }
            $entry.DesktopPolicyError=$false
            return
        }catch{
            # Never forward exception text, which can contain command arguments.
            # Keep the existing boolean flag and distinguish a different failing step.
            if(!$entry.DesktopPolicyError -or $entry.DesktopPolicyStep -ne $policyStep){
                # Route the first occurrence through the worker collector too.
                # It records only the failure category and numeric line.
                if(!$eccFailed){$eccFailed=$_}
                $detail=switch($policyStep){
                    players {'Automatic player check failed. Review the latest roster and connection settings before relying on idle actions.'}
                    schedule {'Automatic schedule evaluation failed. Review the save and restart timers and check the last server activity.'}
                    profile {'Profile validation failed before automatic dispatch. Refresh the profile and verify server ownership. No scheduled stop or restart was sent.'}
                    dispatch {"Automatic $kind delivery is unconfirmed. Check Server Control and the game log before retrying."}
                    completion {'Restart dispatch returned but the timer update failed. Check server status and the next scheduled restart before retrying.'}
                }
                $script:launcherChecks.Add(@{prefix=$key;level='ERROR';text=$detail})
                $entry.DesktopPolicyStep=$policyStep
            }
            $entry.DesktopPolicyError=$true
            if($discordAction.kind){return}
            continue
        }
    }
    Invoke-DesktopCrashTick

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopAutomation' $eccSpan $eccFailed}
    }
}
