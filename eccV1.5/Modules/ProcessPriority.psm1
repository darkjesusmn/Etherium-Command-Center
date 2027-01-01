$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Launch-time priority and explicit live apply; this module starts no polling.
# Live calls retain birth-checked process handles and release them before return.
function _WriteEccPriorityClass {param($Process,[Diagnostics.ProcessPriorityClass]$Priority) $Process.PriorityClass=$Priority}
function _ReadEccPriorityClass {param($Process) $Process.Refresh();return [string]$Process.PriorityClass}
function _RememberEccPriorityBaseline {
    param($SharedState,$Profile,$Source,$Process,[string]$Before,[string]$OwnerRoot='')
    $owner=([string]$Profile.Prefix).ToUpperInvariant()+':'+($Source -replace 'Children$','')
    $birth=$Process.StartTime.ToUniversalTime().Ticks;$birth-=$birth%10L
    $identity=[string]$Process.Id+':'+$birth
    if(-not $OwnerRoot){
        $root=if($Source -like '*Children' -and $SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots[$owner]}else{$null}
        $OwnerRoot=if($root){[string]$root.Pid+':'+$root.StartedUtc}else{$identity}
    }
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if(-not $SharedState.PriorityBaselines){$SharedState.PriorityBaselines=[hashtable]::Synchronized(@{})}
        $key=$owner+'|'+$identity
        if(-not $SharedState.PriorityBaselines.ContainsKey($key)){
            # A new direct launch retires records belonging to the prior instance.
            if($Source -in @('Server','Fika') -and $OwnerRoot -eq $identity){foreach($old in @($SharedState.PriorityBaselines.Keys)){
                if($SharedState.PriorityBaselines[$old].Owner -eq $owner -and $SharedState.PriorityBaselines[$old].Root -ne $OwnerRoot){$SharedState.PriorityBaselines.Remove($old)}
            }}
            if($SharedState.PriorityBaselines.Count -ge 8192){throw 'Priority baseline storage budget reached.'}
            $SharedState.PriorityBaselines[$key]=@{Owner=$owner;Root=$OwnerRoot;Pid=[int]$Process.Id;StartedUtc=$birth;Before=$Before}
        }
        return $SharedState.PriorityBaselines[$key]
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function _PublishEccPriorityStatus {
    param($SharedState,$Profile,$Source,$Record)
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if(-not $SharedState.ProcessPriorityStatus){$SharedState.ProcessPriorityStatus=[hashtable]::Synchronized(@{})}
        $SharedState.ProcessPriorityStatus[([string]$Profile.Prefix).ToUpperInvariant()+':'+$Source]=$Record
        if($Source -in @('Server','Fika')){
            if(-not $SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots=[hashtable]::Synchronized(@{})}
            $key=([string]$Profile.Prefix).ToUpperInvariant()+':'+$Source
            if(-not $Record.StartedUtc){$SharedState.PriorityLaunchRoots.Remove($key)}
            else{
                $ticks=[long]$Record.StartedUtc;$ticks-=$ticks%10L
                $SharedState.PriorityLaunchRoots[$key]=[pscustomobject]@{Prefix=([string]$Profile.Prefix).ToUpperInvariant();Source=$Source;
                    Pid=[int]$Record.Pid;StartedUtc=$ticks;Requested=[string]$Record.Requested;Generation=[guid]::NewGuid().ToString('N')}
            }
        }
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Get-EccOwnedGameRoles {
    param($Owner,$Entry,$Profile,[string]$Prefix,[object[]]$Members)
    # Kernel job membership includes the launcher, helper consoles and game.
    # Never infer that a game exited merely because its launcher is quiet.
    $stamp=($Members|ForEach-Object {"$($_.Pid):$($_.StartedUtc)"}) -join ','
    if($Entry.DesktopRoleView -and $Entry.DesktopRoleView.Generation -ceq $Owner.Generation -and $Entry.DesktopRoleView.Stamp -ceq $stamp){return $Entry.DesktopRoleView}
    $expected=switch([string]$Profile.KnownGame){
        'Minecraft' {if($Profile.EditionId -eq 'bed' -or $Profile.Executable -match '(^|[\\/])bedrock_server\.exe$'){'bedrock_server'}else{'java';'javaw';'minecraft_server'}}
        'Hytale' {'java';'javaw';'HytaleServer'}
        'ProjectZomboid' {'java';'javaw';'ProjectZomboid64';'ProjectZomboid32';'ZuluPlatformx64Architecture'}
        'Palworld' {'PalServer-Win64-Shipping';'PalServer-Win64-Shipping-Cmd'}
        'Satisfactory' {'FactoryServer-Win64-Shipping';'FactoryServer-Win64-Shipping-Cmd'}
        '7DaysToDie' {'7DaysToDieServer'}
        'SPT' {'SPT.Server';'Aki.Server'}
        'Valheim' {'valheim_server'}
        'Terraria' {'TerrariaServer';'tModLoaderServer'}
        'Rust' {'RustDedicated'}
        'Ark' {if($Profile.Executable -match '(^|[\\/])ArkAscendedServer\.exe$'){'ArkAscendedServer'}elseif($Profile.Executable -match '(^|[\\/])ShooterGameServer\.exe$'){'ShooterGameServer'}}
    }
    # A direct JVM is the process ECC launched with the selected arguments.
    # Never treat a second Java helper as the selected JAR. A BAT controls its
    # own runtime, so only its named, job-owned child can establish a target.
    $exe=[string]$Profile.Executable
    $native=[string]$Entry.DesktopNativeImage
    $folder=[IO.Path]::GetFullPath($Profile.FolderPath).TrimEnd('\')+'\'
    $directJava=$exe -in 'java','java.exe' -or $exe -match '\.jar$'
    $target=if($directJava){
        if($Profile.DesktopJavaPath){$Profile.DesktopJavaPath}else{$native}
    }elseif($exe -match '\.exe$'){
        [IO.Path]::GetFullPath([IO.Path]::Combine($folder,$exe))
    }elseif($exe -match '\.lnk$'){$native}
    $shells='cmd','powershell','pwsh','WindowsTerminal','OpenConsole','wscript','cscript','PalServer','FactoryServer'
    $wrapper=$exe -match '\.(bat|cmd)$' -or ($target -and [IO.Path]::GetFileNameWithoutExtension($target) -in $shells)
    $names=if($expected){$expected}else{[string]$Profile.ProcessName -replace '\.exe$',''}
    $starting=$false
    $games=@();$launchers=@();$unknown=@();$details=@()
    foreach($m in $Members){
        $proc=[Diagnostics.Process]::GetProcessById($m.Pid)
        try{
            [void]$proc.Handle
            $birth=$proc.StartTime.ToUniversalTime().Ticks
            if(($birth-($birth%10L)) -ne $m.StartedUtc -or !$Owner.VerifyMember($m.Pid,$m.StartedUtc)){throw 'Owned process changed during inspection.'}
            $name=$proc.ProcessName
            $root=$m.Pid -eq $Owner.RootProcess.Id -and $m.StartedUtc -eq $Owner.RootStartedUtc
            if($name -eq 'conhost' -or $name -in $shells){
                $role='launcher';$launchers+=$m
                if($root -and $name -ne 'conhost'){$starting=$true}
            }else{
                $match=$false
                if($name -ne 'FikaHeadlessManager'){
                    if($wrapper -and $name -in $names){
                        if($name -in 'java','javaw'){
                            $match=$Owner.IsServerJvm($m.Pid,$m.StartedUtc,$Profile.KnownGame,$folder,$Entry.JavaArchive)
                        }else{$match=$proc.MainModule.FileName.StartsWith($folder,[StringComparison]::OrdinalIgnoreCase)}
                    }elseif(!$wrapper -and $target -and ($root -or [IO.Path]::GetFileName($native) -eq 'cmd.exe')){
                        # ShellRedirect wraps the exact selected EXE in cmd.exe.
                        $match=$proc.MainModule.FileName -eq $target -and (!$directJava -or ($root -and $name -eq 'java'))
                    }
                }
                if($match){$role='game';$games+=$m}
                else{$role='unclassified';$unknown+=$m}
            }
            $safe=($name -replace '[^a-zA-Z0-9_.-]','_')
            $details+="$safe.exe PID $($m.Pid) [$role]"
        }finally{$proc.Dispose()}
    }
    if($games.Count -gt 1){
        $unknown+=$games
        $games=@()
        $details=$details -replace '\[game\]','[ambiguous]'
    }
    $starting=$starting -and !$Entry.DesktopObservedGame -and !$unknown.Count
    # An unclassified member could be a replacement game. Do not grant offline
    # status until an observed game exited and only identified wrappers remain.
    $pending=$Entry.DesktopObservedGame -and !$games.Count -and !$unknown.Count -and $launchers.Count
    $reason=if($games.Count){'Game process verified.'}elseif($pending){'Game exited. Launcher still owned. New starts blocked.'}elseif($starting){'Waiting for the launcher to start a verified game.'}elseif(!$Members.Count){'All owned processes exited.'}else{'Game identity not confirmed. Save and stop withheld.'}
    return @{Generation=$Owner.Generation;Stamp=$stamp;Members=$Members;Games=$games;Launchers=$launchers;Pending=$pending;LauncherStarting=$starting;Reason=$reason;Details=($details -join '; ')}
}
function Get-EccPriorityServerMembers {
    param($SharedState,$Prefix,$Binding,[object[]]$Members)
    # The job proves ownership, not which member is the game. Keep standalone
    # non-server jobs on their existing job membership contract.
    if(!$SharedState.DesktopTrackLaunch -and !$Binding.RuntimeEntry){return $Members}
    $entry=$SharedState.RunningServers[$Prefix]
    if(!$Binding -or !$entry -or ![object]::ReferenceEquals($entry,$Binding.RuntimeEntry)){throw 'Server launch binding changed. Refresh before applying priority.'}
    $view=Get-EccOwnedGameRoles $Binding.Owner $entry $SharedState.Profiles[$Prefix] $Prefix $Members
    return $view.Games
}
function Set-EccLaunchedProcessPriority {
    param([Parameter(Mandatory=$true)]$Process,[Parameter(Mandatory=$true)][hashtable]$Profile,
        [Parameter(Mandatory=$true)][hashtable]$SharedState,[ValidateSet('Server','Fika','ServerChildren','FikaChildren')][string]$Source='Server',
        [switch]$TrackDefaultLaunch,[string]$LaunchedImage)
    $requested=if($Profile.ProcessPriority){[string]$Profile.ProcessPriority}else{'Default'}
    $result=[ordered]@{Source=$Source;Requested=$requested;Actual=$null;Applied=$false;Skipped=$false;Pid=$null;StartedUtc=$null;Failure='';AtUtc=[datetime]::UtcNow.ToString('o');WriteAttempted=$false;WriteReturned=$false}
    $launcher=$Source -eq 'Server' -and $LaunchedImage -and [IO.Path]::GetFileNameWithoutExtension($LaunchedImage) -in 'cmd','powershell','pwsh','WindowsTerminal','OpenConsole','wscript','cscript','PalServer','FactoryServer'
    if($requested -eq 'Default' -or $launcher){
        # A suspended wrapper still needs birth-checked job ownership.
        # Default is excluded from descendant priority writes.
        if($TrackDefaultLaunch -or $launcher){
            $result.Pid=$Process.Id
            $result.StartedUtc=$Process.StartTime.ToUniversalTime().Ticks
        }
        # Passive capture permits a later explicit live override/reset; no write.
        try{[void]$Process.Handle;if(-not $Process.HasExited){[void](_RememberEccPriorityBaseline $SharedState $Profile $Source $Process (_ReadEccPriorityClass $Process))}}catch{}
        $result.Skipped=$true;$record=[pscustomobject]$result;_PublishEccPriorityStatus $SharedState $Profile $Source $record;return $record
    }
    try{
        if($requested -notin @('Idle','BelowNormal','Normal','AboveNormal','High','RealTime')){throw "Unsupported process priority '$requested'."}
        if($Process.HasExited){throw 'The launched process exited before priority could be applied.'}
        $result.Pid=$Process.Id;$result.StartedUtc=$Process.StartTime.ToUniversalTime().Ticks
        # Acquire and retain the original launch object's handle before changing priority.
        [void]$Process.Handle
        [void](_RememberEccPriorityBaseline $SharedState $Profile $Source $Process (_ReadEccPriorityClass $Process))
        $result.WriteAttempted=$true
        _WriteEccPriorityClass $Process ([Diagnostics.ProcessPriorityClass]$requested)
        $result.WriteReturned=$true
        $result.Actual=_ReadEccPriorityClass $Process
        if($result.Actual -ine $requested){throw "Windows reported '$($result.Actual)' after requesting '$requested'."}
        $result.Applied=$true
    }catch{$result.Failure=$_.Exception.Message}
    $record=[pscustomobject]$result
    _PublishEccPriorityStatus $SharedState $Profile $Source $record
    $message=if($record.Applied){"[$($Profile.GameName)] $Source process priority applied: $($record.Actual) (PID $($record.Pid))."}else{"[$($Profile.GameName)] $Source process priority FAILED ($requested): $($record.Failure) The server launch remains tracked."}
    if($SharedState.LogQueue){$SharedState.LogQueue.Enqueue($message)}
    return $record
}
function Remove-EccPriorityProfileHistory {
    param([hashtable]$SharedState,[string]$Prefix)
    $prefixKey=$Prefix.ToUpperInvariant()
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if(($SharedState.RunningServers -and $SharedState.RunningServers[$prefixKey]) -or ($SharedState.FikaHeadlessManagers -and $SharedState.FikaHeadlessManagers[$prefixKey])){return}
        if($SharedState.PriorityBaselines){foreach($key in @($SharedState.PriorityBaselines.Keys)){
            if($SharedState.PriorityBaselines[$key].Owner.StartsWith($prefixKey+':',[StringComparison]::OrdinalIgnoreCase)){$SharedState.PriorityBaselines.Remove($key)}
        }}
        if($SharedState.PriorityApplyStatus){$SharedState.PriorityApplyStatus.Remove($prefixKey)}
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function New-EccPriorityApplyRequest {
    param([hashtable]$SharedState,[string]$Prefix,[string]$Requested,[switch]$RealTimeConfirmed)
    if($Requested -notin @('Default','Idle','BelowNormal','Normal','AboveNormal','High','RealTime')){throw 'Unsupported process priority.'}
    if($Requested -eq 'RealTime' -and -not $RealTimeConfirmed){throw 'Realtime requires explicit confirmation.'}
    $prefixKey=$Prefix.ToUpperInvariant();$pins=@{}
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if($SharedState.AppClosing -or -not $SharedState.Profiles.ContainsKey($prefixKey)){throw 'Profile is unavailable.'}
        foreach($source in @('Server','Fika')){
            $table=if($source -eq 'Server'){$SharedState.RunningServers}else{$SharedState.FikaHeadlessManagers}
            $entry=if($table){$table[$prefixKey]}else{$null};$key=$prefixKey+':'+$source
            $root=if($SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots[$key]}else{$null}
            $job=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key]}else{$null}
            $pins[$source]=@{Pid=$(if($entry){[int]$entry.Pid}else{0});StartedUtc=$(if($entry){([datetime]$entry.StartTime).ToUniversalTime().Ticks}else{0L});RootGeneration=$(if($root){[string]$root.Generation}else{''});JobGeneration=$(if($job){[string]$job.Owner.Generation}else{''})}
            if($source -eq 'Server' -and ($entry -or $job) -and ($SharedState.DesktopTrackLaunch -or $job.RuntimeEntry)){
                if(!$job -or !$entry){throw 'Priority needs a verified server launch job.'}
                $games=@(Get-EccPriorityServerMembers $SharedState $prefixKey $job @($job.Owner.Snapshot()))
                if($games.Count -ne 1){throw 'Priority needs one verified game process. Wait for startup or review the launcher.'}
                $pins[$source].GamePid=$games[0].Pid
                $pins[$source].GameBirth=$games[0].StartedUtc
            }
        }
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    @{Prefix=$prefixKey;Requested=$Requested;Pins=$pins;RealTimeConfirmed=[bool]$RealTimeConfirmed;Id=[guid]::NewGuid().ToString('N')}
}
function _AssertEccPriorityRequest {
    param($SharedState,$Request)
    if($SharedState.AppClosing -or $SharedState.StopMonitor -or ($SharedState.ShutdownFlags -and $SharedState.ShutdownFlags[$Request.Prefix])){throw 'ECC/profile is stopping; live priority refused.'}
    if(-not $SharedState.Profiles.ContainsKey($Request.Prefix)){throw 'Profile was removed.'}
    $saved=[string]$SharedState.Profiles[$Request.Prefix].ProcessPriority;if(-not $saved){$saved='Default'}
    if($saved -cne $Request.Requested){throw 'Saved priority changed; live request superseded.'}
    foreach($source in @('Server','Fika')){
        $table=if($source -eq 'Server'){$SharedState.RunningServers}else{$SharedState.FikaHeadlessManagers}
        $entry=if($table){$table[$Request.Prefix]}else{$null};$pin=$Request.Pins[$source];$key=$Request.Prefix+':'+$source
        if(($pin.Pid -eq 0) -ne ($null -eq $entry)){throw 'Running profile changed; request a new live apply.'}
        if($entry -and ($pin.Pid -ne $entry.Pid -or $pin.StartedUtc -ne ([datetime]$entry.StartTime).ToUniversalTime().Ticks)){throw 'Running profile instance changed; live apply refused.'}
        $root=if($SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots[$key]}else{$null}
        $job=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key]}else{$null}
        if([string]$root.Generation -cne $pin.RootGeneration -or [string]$job.Owner.Generation -cne $pin.JobGeneration){throw 'Launch ownership changed; live apply refused.'}
        if($source -eq 'Server' -and $entry -and ($SharedState.DesktopTrackLaunch -or $job.RuntimeEntry)){
            if(!$job -or !$pin.GamePid){throw 'Server identity not pinned. Refresh before applying priority.'}
            $games=@(Get-EccPriorityServerMembers $SharedState $Request.Prefix $job @($job.Owner.Snapshot()))
            if($games.Count -ne 1 -or $games[0].Pid -ne $pin.GamePid -or $games[0].StartedUtc -ne $pin.GameBirth){throw 'The game changed under its launcher. Refresh before applying priority.'}
        }
    }
}
function _GetEccPriorityTopology {
    $rows=@(Get-CimInstance Win32_Process -Property ProcessId,ParentProcessId,CreationDate -ErrorAction Stop | ForEach-Object {
        $birth=([datetime]$_.CreationDate).ToUniversalTime().Ticks;$birth-=$birth%10L
        [pscustomobject]@{Pid=[int]$_.ProcessId;ParentPid=[int]$_.ParentProcessId;StartedUtc=$birth}
    })
    if($rows.Count -gt 32768){throw 'Priority topology budget exceeded.'}
    $seen=@{};foreach($row in $rows){if($seen.ContainsKey($row.Pid)){throw 'Ambiguous duplicate process identity in topology.'};$seen[$row.Pid]=$true}
    return $rows
}
function Invoke-EccLiveProcessPriority {
    param([hashtable]$SharedState,[hashtable]$Request,$Operation)
    $rows=[Collections.Generic.List[object]]::new();$issues=[Collections.Generic.List[string]]::new();$targets=[Collections.Generic.List[object]]::new()
    $prefix=$Request.Prefix;$requested=$Request.Requested;$bindings=@{};$topology=$null
    try{
        if($requested -notin @('Default','Idle','BelowNormal','Normal','AboveNormal','High','RealTime') -or ($requested -eq 'RealTime' -and -not $Request.RealTimeConfirmed)){throw 'Invalid or unconfirmed priority request.'}
        if($Operation){$Operation.ThrowIfCancellationRequested();$Operation.Report('Verifying current priority targets')}
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            _AssertEccPriorityRequest $SharedState $Request
            if(-not $SharedState.PriorityLaunchRoots){$SharedState.PriorityLaunchRoots=[hashtable]::Synchronized(@{})}
            foreach($source in @('Server','Fika')){
                $pin=$Request.Pins[$source];if(-not $pin.Pid){continue};$key=$prefix+':'+$source
                $root=$SharedState.PriorityLaunchRoots[$key]
                if(-not $root){$birth=[long]$pin.StartedUtc;$birth-=$birth%10L;$root=[pscustomobject]@{Prefix=$prefix;Source=$source;Pid=$pin.Pid;StartedUtc=$birth;Requested=$requested;Generation=[guid]::NewGuid().ToString('N')}}
                $job=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key]}else{$null}
                if($job -and ($job.Generation -cne $root.Generation -or $job.Pid -ne $root.Pid -or $job.StartedUtc -ne $root.StartedUtc -or $job.Owner.GetType().FullName -cne 'Ecc.PriorityLaunchJob')){throw 'Native launch ownership is inconsistent.'}
                $bindings[$source]=@{Root=$root;Job=$job;OwnerKey=$key;Identity=([string]$root.Pid+':'+$root.StartedUtc)}
            }
            foreach($source in $bindings.Keys){
                $binding=$bindings[$source];$binding.Root.Requested=$requested
                $binding.Root|Add-Member NoteProperty LiveManaged $true -Force
                $SharedState.PriorityLaunchRoots[$binding.OwnerKey]=$binding.Root
                $Request.Pins[$source].RootGeneration=$binding.Root.Generation
            }
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        $isolationUnavailable=$false;$otherActive=$false
        foreach($other in $SharedState.Profiles.Keys){if($other -ne $prefix -and (($SharedState.RunningServers -and $SharedState.RunningServers[$other]) -or ($SharedState.FikaHeadlessManagers -and $SharedState.FikaHeadlessManagers[$other]))){$otherActive=$true}}
        if($otherActive -and $bindings.Count){try{$topology=@(_GetEccPriorityTopology)}catch{$isolationUnavailable=$true;$issues.Add('Other-profile ancestry could not be checked; child targets are refused.')}}
        foreach($source in $bindings.Keys){
            $binding=$bindings[$source];$members=@()
            if($binding.Job){
                $members=@($binding.Job.Owner.Snapshot())
                $pin=$Request.Pins[$source]
                if($source -eq 'Server' -and $pin.GamePid){
                    $members=@($members|Where-Object {$_.Pid -eq $pin.GamePid -and $_.StartedUtc -eq $pin.GameBirth})
                    if($members.Count -ne 1){throw 'Verified game exited before priority could be applied.'}
                }
            }
            else{
                $birth=[long]$Request.Pins[$source].StartedUtc;$birth-=$birth%10L
                $members=@([pscustomobject]@{Pid=$Request.Pins[$source].Pid;StartedUtc=$birth})
                try{
                    if($null -eq $topology){$topology=@(_GetEccPriorityTopology)}
                    $owned=@{};foreach($item in $members){$owned[$item.Pid]=$item}
                    do{
                        $added=$false
                        foreach($item in $topology){
                            if($owned.ContainsKey($item.Pid)){continue};$parent=$owned[$item.ParentPid]
                            if($parent -and $item.StartedUtc -ge $parent.StartedUtc){if($owned.Count -ge 1024){throw 'Priority ownership budget exceeded.'};$owned[$item.Pid]=$item;$added=$true}
                        }
                    }while($added)
                    $members=@($owned.Values)
                }catch{$issues.Add($source+': process topology unavailable; only the verified root can be changed.')}
            }
            if($members.Count -gt 1024){throw 'Priority native membership budget exceeded.'}
            foreach($member in $members){$targets.Add(@{Source=$source;Pid=[int]$member.Pid;StartedUtc=[long]$member.StartedUtc;Binding=$binding})}
        }
        # Reject conflicting ownership across all currently tracked profiles.
        $topologyIndex=@{};foreach($item in $topology){$topologyIndex[[int]$item.Pid]=$item}
        $claims=@{};foreach($target in $targets){$identity=[string]$target.Pid+':'+$target.StartedUtc;$claims[$identity]=1+[int]$claims[$identity]}
        foreach($target in $targets){
            $process=$null;$actual=$null;$failure='';$before=$null;$proofHandles=[Collections.Generic.List[Diagnostics.Process]]::new()
            try{
                if($Operation){$Operation.ThrowIfCancellationRequested()}
                $identity=[string]$target.Pid+':'+$target.StartedUtc
                if($claims[$identity] -ne 1){throw 'Conflicting target ownership.'}
                if($isolationUnavailable -and $target.Pid -ne $Request.Pins[$target.Source].Pid){throw 'Child ownership isolation is unavailable.'}
                $process=[Diagnostics.Process]::GetProcessById($target.Pid);[void]$process.Handle
                $birth=$process.StartTime.ToUniversalTime().Ticks;$birth-=$birth%10L
                if($process.HasExited -or $birth -ne $target.StartedUtc){throw 'Target exited or PID was reused.'}
                if(-not $target.Binding.Job){
                    # A non-atomic process snapshot is not enough: retain and verify
                    # every parent on the observed path, preventing intermediate PID reuse.
                    $rootPid=[int]$Request.Pins[$target.Source].Pid;$ancestor=$target.Pid;$seen=@{}
                    while($ancestor -ne $rootPid){
                        if($seen[$ancestor] -or $seen.Count -ge 1024){throw 'Ambiguous priority parent chain.'};$seen[$ancestor]=$true
                        $row=$topologyIndex[$ancestor];if(-not $row){throw 'Priority parent chain is unavailable.'}
                        $parent=$topologyIndex[[int]$row.ParentPid]
                        if($row.ParentPid -eq $rootPid){$rootBirth=[long]$Request.Pins[$target.Source].StartedUtc;$rootBirth-=$rootBirth%10L;$parent=@{Pid=$rootPid;StartedUtc=$rootBirth}}
                        if(-not $parent -or $row.StartedUtc -lt $parent.StartedUtc){throw 'Priority parent identity is ambiguous.'}
                        $pin=[Diagnostics.Process]::GetProcessById([int]$parent.Pid);$proofHandles.Add($pin);[void]$pin.Handle
                        $pinBirth=$pin.StartTime.ToUniversalTime().Ticks;$pinBirth-=$pinBirth%10L
                        if($pin.HasExited -or $pinBirth -ne $parent.StartedUtc){throw 'Priority parent exited or its PID was reused.'}
                        $ancestor=[int]$parent.Pid
                    }
                }
                [Threading.Monitor]::Enter($SharedState.SyncRoot)
                try{
                    _AssertEccPriorityRequest $SharedState $Request
                    foreach($other in $SharedState.Profiles.Keys){if($other -eq $prefix){continue};foreach($table in @($SharedState.RunningServers,$SharedState.FikaHeadlessManagers)){
                        $entry=if($table){$table[$other]}else{$null};if($entry -and $entry.Pid -eq $target.Pid){throw 'Target belongs to another tracked profile.'}
                    }}
                    if($SharedState.PriorityLaunchJobs){foreach($otherKey in @($SharedState.PriorityLaunchJobs.Keys)){
                        if($otherKey -like ($prefix+':*')){continue}
                        if($SharedState.PriorityLaunchJobs[$otherKey].Owner.VerifyMember($target.Pid,$birth)){throw 'Target belongs to another profile launch job.'}
                    }}
                    # A tracked root reserves its descendants too, not just its own PID.
                    if($null -ne $topology){
                        $ancestor=$target.Pid;$seen=@{}
                        while($ancestor -and -not $seen[$ancestor]){
                            $seen[$ancestor]=$true
                            foreach($other in $SharedState.Profiles.Keys){if($other -eq $prefix){continue};foreach($table in @($SharedState.RunningServers,$SharedState.FikaHeadlessManagers)){
                                if($table -and $table[$other] -and $table[$other].Pid -eq $ancestor){throw 'Target ancestry belongs to another tracked profile.'}
                            }}
                            $match=$topologyIndex[$ancestor];$ancestor=if($match){$match.ParentPid}else{0}
                        }
                    }
                    if($target.Binding.Job){if(-not $target.Binding.Job.Owner.VerifyMember($target.Pid,$birth)){throw 'Native job no longer owns target.'}}
                    $before=_ReadEccPriorityClass $process
                    $baselineKey=$prefix+':'+$target.Source+'|'+$identity
                    if($requested -eq 'Default'){
                        $baseline=if($SharedState.PriorityBaselines){$SharedState.PriorityBaselines[$baselineKey]}else{$null}
                        if(-not $baseline -or $baseline.Root -ne $target.Binding.Identity){throw 'No recorded baseline for this target; no reset was guessed.'}
                        $desired=$baseline.Before
                        if($desired -eq 'RealTime' -and -not $Request.RealTimeConfirmed){throw 'Recorded Realtime baseline requires explicit confirmation; no reset was performed.'}
                    }else{
                        [void](_RememberEccPriorityBaseline $SharedState @{Prefix=$prefix} $target.Source $process $before $target.Binding.Identity)
                        $desired=$requested
                    }
                    _WriteEccPriorityClass $process ([Diagnostics.ProcessPriorityClass]$desired)
                    $actual=_ReadEccPriorityClass $process
                    if($actual -ine $desired){throw 'Windows did not confirm the requested priority.'}
                }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
            }catch{$failure=$_.Exception.Message}
            finally{foreach($pin in $proofHandles){$pin.Dispose()};if($process){$process.Dispose()}}
            $rows.Add(@{Source=$target.Source;Pid=$target.Pid;StartedUtc=$target.StartedUtc;Before=$before;Actual=$actual;Applied=(-not $failure);Failure=$failure})
        }
    }catch{$issues.Add($_.Exception.Message)}
    $applied=@($rows|Where-Object Applied).Count;$failed=@($rows|Where-Object {-not $_.Applied}).Count
    $success=($failed -eq 0 -and $issues.Count -eq 0)
    $message=if($rows.Count -eq 0 -and $success){'Priority saved. No running target; it applies on the next launch.'}elseif($success){'Priority saved; live priority verified for '+$applied+' process(es).'}else{'Priority saved; live apply incomplete: '+$applied+' verified, '+$failed+' failed. Check Program Log.'}
    $result=@{Success=$success;Message=$message;Outcome=$(if($success){if($rows.Count){'Applied'}else{'Offline'}}else{if($rows.Count){'Partial'}else{'Refused'}});Requested=$requested;Applied=$applied;Failed=$failed;Rows=$rows.ToArray();Issues=$issues.ToArray();AtUtc=[datetime]::UtcNow.ToString('o');RequestId=$Request.Id}
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{if(-not $SharedState.PriorityApplyStatus){$SharedState.PriorityApplyStatus=[hashtable]::Synchronized(@{})};$SharedState.PriorityApplyStatus[$prefix]=$result}finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
    if($SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[Priority]['+$prefix+'] '+$message);foreach($issue in $issues){$SharedState.LogQueue.Enqueue('[WARN][Priority]['+$prefix+'] '+$issue)};foreach($row in $rows){if($row.Failure){$SharedState.LogQueue.Enqueue('[WARN][Priority]['+$prefix+'] PID '+$row.Pid+': '+$row.Failure)}}}
    return $result
}
Export-ModuleMember -Function Set-EccLaunchedProcessPriority,New-EccPriorityApplyRequest,Invoke-EccLiveProcessPriority,Remove-EccPriorityProfileHistory,Get-EccOwnedGameRoles,Get-EccPriorityServerMembers

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ProcessPriority' $script:eccImportClock $false}
