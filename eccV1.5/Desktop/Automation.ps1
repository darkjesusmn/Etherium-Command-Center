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
    }
    $rows=@(Snapshot)
    foreach($row in $rows){
        $key=$row.prefix
        if($row.unknown -or $row.shutdown -or $row.launcherPending -or !$row.online){continue}
        $entry=$state.RunningServers[$key]
        if(!$entry -or !$entry.DesktopRevision){continue}
        try{
            $clock=[Diagnostics.Stopwatch]::StartNew()
            $idle=Invoke-DesktopPlayerPolicy $key
            if($clock.ElapsedMilliseconds -gt 200){
                $script:launcherChecks.Add(@{prefix=$key;level='PERF';text="Player check took $($clock.ElapsedMilliseconds) ms."})
            }
            if($idle.changed){
                $script:launcherChecks.Add(@{prefix=$key;level=$(if($idle.state -eq 'Unavailable'){'WARN'}else{'INFO'});text=$idle.reason})
            }
            $kind=if($idle.stop){'Stop'}else{Invoke-DesktopRoutine -Key $key}
            if($kind -notin 'Stop','Restart'){continue}
            Assert-DesktopScheduleProfile @{prefix=$key;profileRevision=$entry.DesktopRevision}
            $success=$false
            try{
                Invoke-ScheduledServerAction @{kind=$kind;prefix=$key;profileRevision=$entry.DesktopRevision}
                $success=$true
                if($reply.deferred){return}
                $script:launcherChecks.Add(@{prefix=$key;level='INFO';text="Automatic $kind confirmed by Server Control."})
            }finally{
                if($kind -eq 'Restart'){Complete-DesktopRoutine -Key $key -Succeeded $success}
            }
            return
        }catch{
            if(!$entry.DesktopPolicyError){
                $script:launcherChecks.Add(@{prefix=$key;level='ERROR';text='Automatic check failed. Review ownership, saved profile revision and command configuration.'})
            }
            $entry.DesktopPolicyError=$true
            if($discordAction.kind){return}
            continue
        }
        $entry.DesktopPolicyError=$false
    }
    Invoke-DesktopCrashTick

    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopAutomation' $eccSpan $eccFailed}
    }
}
