# Loaded by the desktop server worker. The store lock spans the durable claim
# and dispatch, so a second ECC instance cannot execute the same occurrence.
function Assert-DesktopScheduleProfile($item,[switch]$PublicIdentity){
    $folder=LocalPath ([IO.Path]::Combine($Root,'Profiles'))
    $found=$false
    foreach($file in [IO.DirectoryInfo]::new($folder).EnumerateFiles('*.json')){
        if($file.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        $source=[Ecc.ConfigFiles]::Read($file.FullName,$null)
        $profile=ConvertFrom-Json -InputObject $source.Text
        if($profile.Prefix -ne $item.prefix){continue}
        if($found -or $source.Hash -cne $item.profileRevision){Refuse 'The server profile changed. Reload and review the schedule before saving.'}
        $found=$true
        if($PublicIdentity){
            $identity=@{GameName=[string]$profile.GameName;KnownGame=[string]$profile.KnownGame;Prefix=$item.prefix}
        }
    }
    if(!$found){Refuse 'The scheduled profile is missing. Select a saved server profile.'}
    if($PublicIdentity){return $identity}
}

function Assert-DesktopScheduleFields($item){
    if($item.prefix -isnot [string] -or $item.prefix -cnotmatch '\A[A-Z0-9_-]{1,32}\z' -or
       $item.profileRevision -isnot [string] -or $item.profileRevision -cnotmatch '\A[A-F0-9]{64}\z'){
        Refuse 'Choose a saved profile and reload its current settings.'
    }
    if($item.kind -isnot [string] -or $item.kind -cnotin 'Start','Stop','Restart' -or
       $item.repeat -isnot [string] -or $item.repeat -cnotin 'Once','Daily','Weekly','Interval'){
        Refuse 'Choose an available server action and repeat option.'
    }
    if(($item.due -isnot [long] -and $item.due -isnot [int]) -or $item.due -lt 0 -or $item.due -gt 32503680000000){
        Refuse 'Choose a valid operation date.'
    }
    if($item.repeat -eq 'Interval' -and (($item.minutes -isnot [long] -and $item.minutes -isnot [int]) -or
        $item.minutes -lt 1 -or $item.minutes -gt 525600)){Refuse 'Interval must be 1 to 525600 whole minutes.'}
}

function Get-DesktopCalendarDue([datetime]$date,[int]$clockMs,[TimeZoneInfo]$zone){
    # Convert an unspecified wall time in the host zone. A repeated hour uses
    # standard time once. A missing hour moves to the first available minute.
    $local=[datetime]::SpecifyKind($date.AddMilliseconds($clockMs),[DateTimeKind]::Unspecified)
    while($zone.IsInvalidTime($local)){$local=$local.AddTicks(-($local.Ticks%[timespan]::TicksPerMinute)).AddMinutes(1)}
    [DateTimeOffset]::new([TimeZoneInfo]::ConvertTimeToUtc($local,$zone)).ToUnixTimeMilliseconds()
}

function Set-DesktopNextOccurrence($item,[long]$now,[TimeZoneInfo]$zone=[TimeZoneInfo]::Local){
    if($item.repeat -eq 'Once'){$item.enabled=$false;return}
    if($item.due -gt $now){return} # Manual Run before a recurring deadline preserves that deadline.
    if($item.repeat -eq 'Interval'){
        $step=[long]$item.minutes*60000
        $item.due=[long]($now+$step-(($now-$item.due)%$step))
        return
    }
    $days=if($item.repeat -eq 'Weekly'){7}else{1}
    $start=[TimeZoneInfo]::ConvertTime([DateTimeOffset]::FromUnixTimeMilliseconds($item.due),$zone).Date
    $today=[TimeZoneInfo]::ConvertTime([DateTimeOffset]::FromUnixTimeMilliseconds($now),$zone).Date
    $elapsed=[int]($today-$start).Days
    $date=$start.AddDays([math]::Max($days,($elapsed-($elapsed%$days))))
    do{
        $item.due=Get-DesktopCalendarDue $date $item.clockMs $zone
        $date=$date.AddDays($days)
    }while($item.due -le $now)
    $item.offsetMinutes=[int]$zone.GetUtcOffset([DateTimeOffset]::FromUnixTimeMilliseconds($item.due)).TotalMinutes
}

function Save-DesktopScheduleStore($store){
    $json=ConvertTo-Json -InputObject $store.data -Depth 5 -Compress
    try{
        Assert-EccPortableStorage $Root
        if($store.hash){
            # High-frequency ECC journal. Do not keep a revision for every write.
            $saved=[Ecc.ConfigFiles]::Save($store.dir,$store.name,$json,$store.hash,65001,$true,$null)
        }else{
            $saved=[Ecc.ConfigFiles]::Create($store.dir,$store.name,$json,$null)
        }
        $store.hash=$saved.Hash
    }catch{Refuse 'Could not verify the Operations file. Check local folder permissions and refresh before retrying.'}
}

function Add-DesktopManualHistory($request,[bool]$ok){
    if($request.action -cnotin 'Start','Stop','Restart' -or $request.prefix -notmatch '\A[A-Z0-9_-]{1,32}\z'){return}
    $null=Invoke-DesktopSchedule $request -Manual -Succeeded:$ok
}

function Invoke-DesktopSchedule($request,[switch]$Manual,[switch]$Succeeded,[switch]$FinishRestart,[TimeZoneInfo]$CalendarZone){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $op=$request.op
    if($FinishRestart){$op='FinishRestart'}
    elseif($Manual){$op='Manual'}
    elseif($op -isnot [string] -or $op -cnotin 'List','Save','Pause','Resume','Delete','Run','Tick'){Refuse 'Unknown schedule request.'}
    else{
        # Reject unrecognized instructions rather than silently executing a
        # partial request (for example, a restart with a backup or file copy).
        $fields=if($request -is [Collections.IDictionary]){$request.Keys}else{$request.PSObject.Properties.Name}
        foreach($field in $fields){
            if($field -notin 'action','op','enqueued','id','version','prefix','profileRevision','kind','pid','started','gameIdentity','due','repeat','minutes','enabled'){
                Refuse 'Unsupported schedule option. Review the schedule before trying again.'
            }
        }
        if($null -ne $request.kind -and ($request.kind -isnot [string] -or $request.kind -cnotin 'Start','Stop','Restart')){
            Refuse 'Choose an available server action and repeat option.'
        }
    }
    Assert-EccPortableStorage $Root
    $dir=LocalPath ([IO.Path]::Combine($Root,'Config'))
    $null=[IO.Directory]::CreateDirectory($dir)
    $name='DesktopOperations.json'
    $path=LocalPath ([IO.Path]::Combine($dir,$name))
    $lockPath=LocalPath ($path+'.lock')
    try{$scheduleLock=[IO.File]::Open($lockPath,'OpenOrCreate','ReadWrite','None')}
    catch{Refuse 'Operations is busy or cannot access its local configuration folder. Retry shortly.'}
    try{
        $store=@{dir=$dir;name=$name;hash=$null}
        $data=[pscustomobject]@{schema=1;schedules=@();history=@()}
        $clockChanged=$false
        if(!$CalendarZone){
            # The worker stays alive across Windows time zone changes. Refresh
            # the .NET cache at most once per scheduler rescan interval.
            if(!$script:scheduleZoneAge -or $script:scheduleZoneAge.Elapsed.TotalSeconds -ge 30){
                [TimeZoneInfo]::ClearCachedData()
                $script:scheduleZoneAge=[Diagnostics.Stopwatch]::StartNew()
            }
            $CalendarZone=[TimeZoneInfo]::Local
        }
        if([IO.File]::Exists($path)){
            try{
                $source=[Ecc.ConfigFiles]::Read($path,$null)
                $store.hash=$source.Hash
                $data=ConvertFrom-Json -InputObject $source.Text
                if($data.schema -ne 1 -or $data.schedules -isnot [array] -or $data.history -isnot [array] -or
                   $data.schedules.Count -gt 512 -or $data.history.Count -gt 512){throw 'schema'}
                $seen=@{}
                foreach($row in $data.schedules){
                    Assert-DesktopScheduleFields $row
                    foreach($field in $row.PSObject.Properties.Name){
                        if($field -notin 'id','version','prefix','profileRevision','kind','repeat','minutes','due','clockMs','enabled','offsetMinutes'){throw 'unknown schedule option'}
                    }
                    if($row.id -cnotmatch '\A[a-f0-9]{32}\z' -or $seen[$row.id] -or
                       $row.version -lt 1 -or $row.enabled -isnot [bool] -or ($row.clockMs -isnot [int] -and $row.clockMs -isnot [long]) -or
                       $row.clockMs -lt 0 -or $row.clockMs -ge 86400000){throw 'invalid record'}
                    $seen[$row.id]=$true
                    if($row.repeat -notin 'Daily','Weekly'){continue}
                    # Keep the calendar date even if the new zone is across
                    # midnight. Schema 1 legacy rows have no offset, so retain
                    # their already published first instant without guessing.
                    $instant=[DateTimeOffset]::FromUnixTimeMilliseconds($row.due)
                    $offset=[int]$CalendarZone.GetUtcOffset($instant).TotalMinutes
                    if($null -eq $row.offsetMinutes){
                        Add-Member -InputObject $row -NotePropertyName offsetMinutes -NotePropertyValue $offset -Force
                        $clockChanged=$true
                    }elseif(($row.offsetMinutes -isnot [int] -and $row.offsetMinutes -isnot [long]) -or
                            $row.offsetMinutes -lt -840 -or $row.offsetMinutes -gt 840){throw 'invalid calendar offset'}
                    elseif($offset -ne $row.offsetMinutes){
                        $date=$instant.UtcDateTime.AddMinutes($row.offsetMinutes).Date
                        $rebased=Get-DesktopCalendarDue $date $row.clockMs $CalendarZone
                        # Keep the published instant at the two schema limits.
                        # Writing an out-of-range date would block the whole queue.
                        if($rebased -lt 0 -or $rebased -gt 32503680000000){continue}
                        $row.due=$rebased
                        $row.offsetMinutes=[int]$CalendarZone.GetUtcOffset([DateTimeOffset]::FromUnixTimeMilliseconds($row.due)).TotalMinutes
                        $row.version++
                        $clockChanged=$true
                    }
                }
            }catch{Refuse 'DesktopOperations.json could not be verified. No scheduled action was started. Check the file before retrying.'}
        }
        $store.data=$data
        $now=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
        $item=$null
        if($FinishRestart){
            $event=$data.history | Where-Object {$_.id -ceq $request.event.id -and $_.time -eq $request.event.time -and $_.status -eq 'Interrupted'} | Select-Object -First 1
            if(!$event){Refuse 'Pending restart history unavailable.'}
            $event.status=if($request.success){'Succeeded'}else{'Failed'}
            $event.message=if($request.success){'Server Control confirmed the replacement process.'}else{'Replacement launch failed. Check server status.'}
        }elseif($op -eq 'Tick'){
            foreach($row in $data.schedules){
                if($row.enabled -and $row.due -le $now -and (!$item -or $row.due -lt $item.due)){$item=$row}
            }
        }elseif($op -notin 'List','Manual' -and ($op -ne 'Save' -or $request.id)){
            if($request.id -isnot [string] -or $request.id -cnotmatch '\A[a-f0-9]{32}\z'){Refuse 'Select an existing schedule.'}
            foreach($row in $data.schedules){if($row.id -ceq $request.id){$item=$row;break}}
            if(!$item -or ($request.version -isnot [int] -and $request.version -isnot [long]) -or $item.version -ne $request.version){
                Refuse 'This schedule changed. Refresh Operations before trying again.'
            }
        }
        if($op -eq 'Save'){
            Assert-DesktopScheduleFields $request
            if($request.due -le $now){Refuse 'Choose a future time for the operation.'}
            Assert-DesktopScheduleProfile $request
            if(!$item){
                if($data.schedules.Count -ge 512){Refuse 'Remove an old schedule before adding another.'}
                $item=[pscustomobject]@{id=[guid]::NewGuid().ToString('N');version=0;prefix='';profileRevision='';kind='';repeat='';minutes=0;due=0;clockMs=0;enabled=$true}
                $data.schedules+=@($item)
            }
            foreach($key in 'prefix','profileRevision','kind','repeat','due'){$item.$key=$request.$key}
            $item.minutes=if($item.repeat -eq 'Interval'){[int]$request.minutes}else{0}
            $local=[TimeZoneInfo]::ConvertTime([DateTimeOffset]::FromUnixTimeMilliseconds($item.due),$CalendarZone)
            $item.clockMs=[int]$local.TimeOfDay.TotalMilliseconds
            if($item.repeat -in 'Daily','Weekly'){
                Add-Member -InputObject $item -NotePropertyName offsetMinutes -NotePropertyValue ([int]$local.Offset.TotalMinutes) -Force
            }else{$item.PSObject.Properties.Remove('offsetMinutes')}
            $item.enabled=if($request.enabled -is [bool]){$request.enabled}else{$true}
            $item.version++
        }elseif($op -eq 'Delete'){
            $data.schedules=@($data.schedules | Where-Object id -ne $request.id)
        }elseif($op -eq 'Pause' -or $op -eq 'Resume'){
            $item.enabled=$op -eq 'Resume'
            if($item.enabled){
                Assert-DesktopScheduleProfile $item
                if($item.due -le $now -and $item.repeat -eq 'Once'){Refuse 'Choose a new time for this expired operation.'}
                if($item.due -le $now){Set-DesktopNextOccurrence $item $now $CalendarZone}
            }
            $item.version++
        }
        # Check the effective next deadline under the same lock as dispatch.
        # Resume can move a missed occurrence, and different repeats can converge.
        $conflicts=@()
        if($item -and $item.enabled -and $op -in 'Save','Resume','Run','Tick'){
            $conflicts=@(foreach($row in $data.schedules){
                if($row.enabled -and $row.id -cne $item.id -and $row.prefix -eq $item.prefix -and $row.due -eq $item.due){
                    $row
                }
            })
            if($conflicts.Count -and $op -ne 'Tick'){
                Refuse 'Another operation is scheduled for this server at the same time. Choose a different time or pause the other operation.'
            }
        }
        if(!$FinishRestart){$event=$null}
        if($Manual){
            $event=[pscustomobject]@{prefix=$request.prefix.ToUpperInvariant();kind=$request.action;time=$now;
                status=$(if($Succeeded){'Succeeded'}else{'Failed'});
                message=$(if($request.automatic){if($Succeeded){'Automatic action confirmed by Server Control.'}else{'Automatic action failed. Review Live Logs.'}}elseif($Succeeded){'Manual operation confirmed by Server Control.'}else{'Manual operation failed. Check server status and Live Logs.'})}
            $data.history=@($event)+@($data.history | Select-Object -First 511)
        }elseif($conflicts.Count){
            # Consume the entire group in one write so the next tick cannot
            # dispatch the last row left at this deadline.
            $skipped=@(foreach($row in (@($item)+$conflicts)){
                [pscustomobject]@{id=$row.id;prefix=$row.prefix;kind=$row.kind;time=$now;due=$row.due;
                    status='Skipped';message='Multiple operations were due for this server at the same time. ECC skipped them all. Review the schedules and choose separate times.'}
                Set-DesktopNextOccurrence $row $now $CalendarZone
                $row.version++
            })
            $event=$skipped[0]
            $data.history=@(($skipped+$data.history) | Select-Object -First 512)
        }elseif($item -and $op -in 'Run','Tick'){
            if(!$item.enabled){Refuse 'Resume this operation before running it.'}
            $actionTarget=@{action=$op;prefix=$item.prefix;profileRevision=$item.profileRevision;kind=$item.kind;enqueued=$item.due}
            if($op -eq 'Run'){
                $actionTarget.enqueued=if($request.enqueued){$request.enqueued}else{$now}
                if($item.kind -ne 'Start'){
                    # Refuse stale reviews before advancing a one-time schedule or writing history.
                    if($item.prefix -cne $request.prefix -or $item.kind -cne $request.kind -or $item.profileRevision -cne $request.profileRevision){
                        Refuse 'Run now refused. The reviewed schedule target changed. Refresh Operations and review it again.'
                    }
                    Assert-DesktopScheduleProfile $item
                    $actionTarget.pid=$request.pid
                    $actionTarget.started=$request.started
                    $actionTarget.gameIdentity=$request.gameIdentity
                    $null=Invoke-ScheduledServerAction $actionTarget -ReviewOnly
                    $actionTarget.dispatchAttempted=$false
                }
            }
            $event=[pscustomobject]@{id=$item.id;prefix=$item.prefix;kind=$item.kind;time=$now;due=$item.due;
                status='Interrupted';message='ECC did not record the final result. Check the server before retrying.'}
            $data.history=@($event)+@($data.history | Select-Object -First 511)
            Set-DesktopNextOccurrence $item $now $CalendarZone
            $item.version++
            if($op -eq 'Tick' -and $now-$event.due -gt 120000){
                $event.status='Skipped'
                $event.message='More than two minutes overdue. ECC skipped this occurrence.'
            }else{
                try{Assert-DesktopScheduleProfile $item}
                catch{
                    $item.enabled=$false
                    $event.status='Failed'
                    $event.message='The saved profile changed or is unavailable. Review the profile and edit this schedule.'
                }
                if($event.status -eq 'Interrupted'){
                    # Commit the next deadline before touching a server. A crash
                    # leaves an explicit unknown outcome and never replays it.
                    Save-DesktopScheduleStore $store
                    try{
                        $null=Write-DesktopScheduleProgress $item
                        $null=Invoke-ScheduledServerAction $actionTarget
                        if($reply.deferred){
                            $script:deferredRestarts[$item.prefix].Event=$event
                            $event.message='Stop confirmed. Waiting for replacement launch. Check status if ECC exits.'
                        }else{
                            $event.status='Succeeded'
                            $event.message='Server Control confirmed the operation.'
                        }
                    }catch{
                        $event.status='Failed'
                        $event.message='Server Control could not confirm the action. Check server status and Live Logs.'
                        # A second identity check can refuse after durable claim.
                        # Restore only an undispatched one-time task. An uncertain
                        # command must stay consumed so it cannot replay.
                        if($actionTarget.ContainsKey('dispatchAttempted') -and !$actionTarget.dispatchAttempted -and
                           $_.Exception -is [IO.InvalidDataException]){
                            if($item.repeat -eq 'Once'){$item.enabled=$true}
                            $event.message='Server identity changed before dispatch. No command was sent. Review the schedule and Server Control again.'
                        }
                    }
                }
            }
        }
        if($op -ne 'List' -and ($op -ne 'Tick' -or $event -or $clockChanged)){Save-DesktopScheduleStore $store}
        $next=$null
        foreach($row in $data.schedules){if($row.enabled -and ($null -eq $next -or $row.due -lt $next)){$next=$row.due}}
        if($null -ne $reply){$reply.nextDue=$next}
        if($Manual){return}
        if($null -ne $reply -and $event){$reply.outcome=$event}
        if($op -eq 'Tick' -or ($FinishRestart -and $request.original -eq 'Tick')){return $event}
        @{schedules=@($data.schedules | Sort-Object due);history=$data.history}
    }finally{$scheduleLock.Dispose()}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopSchedule' $eccSpan $eccFailed}
    }
}
