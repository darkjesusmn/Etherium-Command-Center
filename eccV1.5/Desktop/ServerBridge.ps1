[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root,[switch]$ArchiveSearch)
# One process per native desktop session. Keep stdin handles, job objects and
# process identity in this runspace, never accept executable paths from the UI.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1" -PortableRoot $Root
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
$replyPrefix='ECC:'
if($env:ECC_SERVER_NONCE){$replyPrefix+=$env:ECC_SERVER_NONCE+':';$env:ECC_SERVER_NONCE=$null}
# Native children may inherit stdout. Keep protocol traffic (including progress)
# on a non-inheritable handle. Standalone bridge clients still use stdout.
$replyPipe=$null
$script:detachSignal=$null
if($env:ECC_DETACH_EVENT -and $env:ECC_SERVER_PIPE){
    $script:detachSignal=[Threading.EventWaitHandle]::OpenExisting($env:ECC_DETACH_EVENT)
    $env:ECC_DETACH_EVENT=$null
}
if($env:ECC_SERVER_PIPE){
    $replyPipe=[IO.Pipes.NamedPipeClientStream]::new('.',$env:ECC_SERVER_PIPE,[IO.Pipes.PipeDirection]::Out)
    $env:ECC_SERVER_PIPE=$null
    $replyPipe.Connect(10000)
    $replyWriter=[IO.StreamWriter]::new($replyPipe,$utf8)
    $replyWriter.AutoFlush=$true
    [Console]::SetOut($replyWriter)
}
$tails=[Collections.Generic.List[object]]::new()
. (Join-Path $PSScriptRoot LocalGuards.ps1)
. (Join-Path $PSScriptRoot ManagedLauncher.ps1)
function LoadProfile($key,$revision,[switch]$RevisionOnly){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $found=$null
    $dir=LocalPath ([IO.Path]::Combine($Root,'Profiles'))
    foreach($file in [IO.DirectoryInfo]::new($dir).EnumerateFiles('*.json')){
        # Match ProfileBridge eligibility. Keep identity and revision failures outside this catch.
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){continue}
            $data=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$data.Text.TrimStart().StartsWith('{')){continue}
            $item=ConvertFrom-Json -InputObject $data.Text
        }catch{continue}
        if($item.Prefix -isnot [string] -or $item.Prefix -ne $key){continue}
        if($found -or $data.Hash -cne $revision){Refuse 'Profile changed. Reload it before launching.'}
        $found=ConvertTo-Hashtable $item
    }
    if(!$found){Refuse 'Saved profile not found.'}
    if($RevisionOnly){return}
    $found.Prefix=$key
    $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$found.FolderPath))
    if(![IO.Directory]::Exists($folder) -or $folder.Length -le 3){Refuse 'Server folder is missing.'}
    $found.FolderPath=$folder
    [void](Initialize-EccProfileSchema -Profile $found)
    Initialize-EccDesktopShutdown -Profile $found
    [void](Test-ProfileSafety -Profile $found)
    if(!$ArchiveSearch){
    $exe=[string]$found.Executable
    Assert-EccDesktopServerFiles $folder $exe $found.KnownGame {param($path) LocalPath $path}
    $editionPlan=Assert-EccEditionIdentity -Profile $found -Launch -PassThru
    if($editionPlan.edition -in 'bed','terraria' -or
        ($editionPlan.edition -eq 'rust' -and $found.LaunchArgs -notmatch '(?:^|\s)-logfile(?:\s|=)')){
        # These direct console launches have no selected file sink. Keep the
        # per-launch capture separate from game files and prior sessions.
        $found.DisableFileTail=$true
    }
    # Java targets are resolved against the effective working directory by
    # Assert-EccLaunchJava on preflight and start, never the log reader.
    if($exe -notin 'java','java.exe' -and $exe -notmatch '\.jar$'){
        $path=LocalPath ([IO.Path]::Combine($folder,$exe))
        if(!$path.StartsWith($folder.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase) -or
           $exe -notmatch '\.(exe|bat|jar|lnk)$' -or ![IO.File]::Exists($path)){Refuse 'Check the saved server executable in Server Manager.'}
        if($exe -match '\.lnk$'){
            $shell=New-Object -ComObject WScript.Shell
            try{
                $shortcut=$shell.CreateShortcut($path)
                $target=LocalPath ([Environment]::ExpandEnvironmentVariables($shortcut.TargetPath))
                Assert-EccDesktopServerFiles ([IO.Path]::GetDirectoryName($target)) ([IO.Path]::GetFileName($target)) $found.KnownGame {param($path) LocalPath $path}
                if($shortcut.WorkingDirectory){[void](LocalPath ([Environment]::ExpandEnvironmentVariables($shortcut.WorkingDirectory)))}
                if($shortcut.Arguments -match '\\\\'){Refuse 'Network paths are not supported.'}
            }finally{
                if($shortcut){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shortcut)}
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell)
            }
        }
    }
    if($found.LaunchArgs -match '\\\\'){Refuse 'Network launch paths are not supported.'}
    [void]$found.Remove('DesktopManagedBatch')
    if($found.EccDesktop.launch -eq 'Managed copy' -and $exe -match '\.bat$'){
        $check=Invoke-DesktopLauncher -Profile $found -Operation Inspect
        $level=if($check.state -eq 'Ready'){'INFO'}else{'ERROR'}
        $script:launcherChecks.Add(@{prefix=$key;level=$level;text=("Managed launcher check took {0} ms. {1}" -f $check.durationMs,$check.message)})
        if($check.state -ne 'Ready'){Refuse $check.message}
        $found.DesktopManagedBatch=$check.managedFile
        if($check.useVendorDirectory){$found.WorkingDirectory=$folder}
    }
    }
    if($found.ServerLogPath -match '[*?]' -and $found.LogStrategy -eq 'NewestFile'){
        $found.ServerLogRoot=[IO.Path]::GetDirectoryName($found.ServerLogPath)
        $found.ServerLogFile=[IO.Path]::GetFileName($found.ServerLogPath)
        $found.ServerLogPath=''
    }
    # Match ServerManager's NewestFile fallback. An explicit root already includes the subdirectory.
    if(!$found.ServerLogRoot -and $found.LogStrategy -eq 'NewestFile'){
        $found.ServerLogRoot=[IO.Path]::Combine($folder,[string]$found.ServerLogSubDir)
    }
    if($found.LogStrategy -eq 'ValheimUserFolder' -and !$found.ServerLogPath){
        if(!$found.ServerLogRoot){
            $low=& (Get-Module ProfileManager) { _GetWindowsLocalLowPath }
            if(!$low){Refuse 'Select the Valheim log folder in Server Manager.'}
            $found.ServerLogRoot=[IO.Path]::Combine($low,'IronGate','Valheim')
        }
        $found.ServerLogPath=[IO.Path]::Combine($found.ServerLogRoot,'valheim_server.log')
    }
    foreach($setting in 'WorkingDirectory','ServerLogPath','ServerLogRoot'){
        if($found[$setting]){
            $found[$setting]=LocalPath ([IO.Path]::Combine($folder,[Environment]::ExpandEnvironmentVariables([string]$found[$setting])))
        }
    }
    if($ArchiveSearch){return $found}
    if($found.KnownGame -eq 'Satisfactory' -and $found.StopMethod -ne 'SatisfactoryApi'){
        Refuse 'Satisfactory requires API Shutdown. Review the stop method before launching.'
    }
    if(($found.StopMethod -notin '','stdin','processKill','processName','SatisfactoryApi' -and !($found.StopMethod -eq 'manual' -and $found.KnownGame -eq 'Ark')) -or
       $found.SaveMethod -notin '','none','stdin','rest','SatisfactoryApi'){
        Refuse 'This profile uses a shutdown transport not supported by local Server Control.'
    }
    foreach($setting in 'SatisfactoryApiHost','TelnetHost','RestHost','RconHost'){
        if($found[$setting] -and $found[$setting] -notin 'localhost','127.0.0.1','::1'){Refuse 'Use a loopback command address for local Server Control.'}
    }
    # Job tracking is independent of an explicit priority override.
    if(!$found.ProcessPriority){$found.ProcessPriority='Default'}
    if($found.ProcessPriority -notin 'Default','Idle','BelowNormal','Normal','AboveNormal','High','RealTime'){Refuse 'Invalid process priority.'}
    # Never redirect a console onto the game's own log. Only supply a local
    # capture when no file strategy is available. This copy is never persisted.
    if($found.LogStrategy -eq 'ValheimUserFolder' -and !$found.DisableFileTail){
        # Valheim owns this log. Redirecting stdout onto it risks truncation.
        $found.CaptureOutput=$false
    }
    if($found.Executable -notmatch '\.lnk$' -and ($found.DisableFileTail -or
        (!$found.ServerLogPath -and $found.LogStrategy -notin 'NewestFile','PZSessionFolder','SPTSessionFolder'))){
        $found.ServerLogPath=LocalPath ([IO.Path]::Combine($Root,'Logs','ServerControl',($key+'-'+[guid]::NewGuid().ToString('N')+'.log')))
        $found.CaptureOutput=$true
        $found.CaptureOutputMode='Native'
    }
    return $found

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'LoadProfile' $eccSpan $eccFailed}
    }
}
function Protect-DesktopLine([string]$text,$profile){
    $text=$text -replace '\x1b\[[0-9;]*m',''
    if($text -match '\[HytaleServer\]\s+No server tokens configured\.'){return '[Hytale] Server login required before players can join.'}
    if($text -match '\[AbstractCommand\]\s+DEVICE AUTHORIZATION'){return '[Hytale] Open Server Login for the private approval link and code.'}
    if($text -match '\[AbstractCommand\]\s+Waiting for authorization'){return '[Hytale] Waiting for browser approval.'}
    if($text -match 'user_code\s*=|Enter\s+code\s*:|\[AbstractCommand\]\s+(?:Or )?Visit:'){return ''}
    foreach($field in $profile.Keys){
        if($field -match 'password|secret|token|apikey' -and $profile[$field] -is [string] -and $profile[$field]){
            $text=$text.Replace([string]$profile[$field],'[redacted]')
        }
    }
    if($text -match '(?i)(password|passwd|secret|token|api[-_]?key|authorization)\W{1,6}\S'){return '[Sensitive log line omitted]'}
    return ($text -replace '[\x00-\x08\x0b-\x1f]',' ')
}
function Resolve-DesktopLogs($tail){
    $p=$tail.Profile
    if($tail.Runtime -and $tail.Runtime -notmatch '[*?]|\$LOGFILE'){return $tail.Runtime}
    if(!$p.ServerLogRoot){return}
    $rootDir=LocalPath $p.ServerLogRoot
    if(![IO.Directory]::Exists($rootDir)){return}
    $searchDirs=@($rootDir)
    $session=$p.LogStrategy -in 'PZSessionFolder','SPTSessionFolder'
    if($session){
        $latest=[IO.DirectoryInfo]::new($rootDir).EnumerateDirectories() |
            Where-Object {!($_.Attributes -band [IO.FileAttributes]::ReparsePoint)} |
            Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
        if($latest){$searchDirs+=LocalPath $latest.FullName}
    }
    $patterns=if($p.LogStrategy -eq 'PZSessionFolder'){
        @($p.ServerLogFileDebug,$p.ServerLogFileUser,$p.ServerLogFileChat,'DebugLog-server.txt','*_DebugLog-server.txt','*_user.txt','*_chat.txt') |
            Where-Object {$_} | Select-Object -Unique
    }
        elseif($p.ServerLogFile -and $p.ServerLogFile -ne '$LOGFILE'){$p.ServerLogFile}
        else{'*.log'}
    foreach($pattern in $patterns){
        if($pattern -match '[/\\:]' -or $pattern -notmatch '\.(log|txt)$'){continue}
        $file=$null
        foreach($folder in $searchDirs){
            foreach($entry in [IO.DirectoryInfo]::new($folder).EnumerateFiles($pattern)){
                if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
                if(!$file -or $entry.LastWriteTimeUtc -gt $file.LastWriteTimeUtc){$file=$entry}
            }
        }
        if($file){$file.FullName}
    }
}
function Invoke-DesktopLogBatch($key,$secrets,$history,$lines){
    $ErrorActionPreference='Stop'
    if($history){
        $file=[IO.File]::Open($history.Path,'Open','Read','ReadWrite, Delete')
        try{
            $probe=[IO.StreamReader]::new($file,[Text.Encoding]::UTF8,$true,1024,$true)
            try{[void]$probe.Peek();$encoding=$probe.CurrentEncoding}finally{$probe.Dispose()}
            $start=[math]::Max([long]0,([long]$history.End-32768))
            $start-=$start%4
            $file.Position=$start
            $bytes=[byte[]]::new($history.End-$start)
            for($n=0;$n -lt $bytes.Length;$n+=$read){
                $read=$file.Read($bytes,$n,$bytes.Length-$n)
                if(!$read){throw 'History truncated.'}
            }
        }finally{$file.Dispose()}
        $lines=$encoding.GetString($bytes).TrimStart([char]0xfeff) -split '\r\n|\r|\n'
        $skip=[math]::Max([int]($start -gt 0),($lines.Length-41))
        $lines=@($lines | Select-Object -Skip $skip)
    }
    foreach($raw in $lines){
        $text=Protect-DesktopLine $raw $secrets
        if(!$text){continue}
        $level=if($text -match '\b(ERROR|FATAL|EXCEPTION)\b'){'ERROR'}elseif($text -match '\bWARN(ING)?\b'){'WARN'}else{'INFO'}
        if($history){$text='[History] '+$text}
        @{prefix=$key;level=$level;text=$text}
    }
}
function Stop-DesktopLogBatch($source){
    if($source.Work){$source.Work.Stop();$source.Work.Dispose();$source.Work=$null}
    $source.History=$null
    $source.Ready.Clear()
}
function Start-DesktopLogBatch($source,$tail,$lines){
    if(!$script:logPool){
        $script:logPool=[RunspaceFactory]::CreateRunspacePool(1,2)
        $script:logPool.Open()
        $script:logCode='param($key,$secrets,$history,$lines) function Protect-DesktopLine {'+${function:Protect-DesktopLine}+'} & {'+${function:Invoke-DesktopLogBatch}+'} $key $secrets $history $lines'
    }
    $ps=[PowerShell]::Create()
    try{
        $ps.RunspacePool=$script:logPool
        $null=$ps.AddScript($script:logCode).AddArgument($tail.Key).AddArgument($tail.Secrets).AddArgument($source.History).AddArgument($lines)
        $source.Pending=$ps.BeginInvoke()
        $source.Work=$ps
    }catch{$ps.Dispose();throw}
}
function Test-DesktopEditionStartup($edition,[string]$Line){
    # An edition-specific startup observation is not a player connection.
    # Only new live lines that passed the reader and launch checks reach here.
    if(!$edition -or $Line.Length -gt 1024 -or $Line -match '[<>\x00-\x1f]|\bchat\b'){return $false}
    switch($edition.id){
        bed {return $Line -match '^(?:\[\d{4}-\d\d-\d\d [0-9:.]+ INFO\]\s*)?Server started\.\s*$'}
        terraria {return $Line -match '^Listening on port ([0-9]{1,5})\.?\s*$' -and [int]$Matches[1] -eq $edition.port}
        rust {return $Line -match '^Server startup complete[.!]?\s*$'}
        {$_ -in 'ase','asa'} {return $Line -match '^(?:\[[\d. :-]+\]){0,2}\s*Server:\s*"[^"]{1,128}" has successfully started!\s*$'}
    }
    return $false
}
function Update-DesktopReaders($tail,[switch]$BeforeLaunch){
    $now=[datetime]::UtcNow
    if(!$BeforeLaunch -and $tail.Rescan -gt $now){return}
    $tail.Rescan=$now.AddSeconds(3)
    $next=@{}
    foreach($path in (Resolve-DesktopLogs $tail)){
        $path=LocalPath $path
        if($tail.Readers[$path]){$next[$path]=$tail.Readers[$path];continue}
        $anchor=$BeforeLaunch -and [IO.File]::Exists($path)
        $reader=[Ecc.BoundedLogReader]::new($path,$anchor,32768)
        $source=@{Reader=$reader;Ready=[Collections.Generic.Queue[object]]::new()}
        # A newly discovered file may predate the launch. Only pre-anchored
        # readers and fresh files can supply startup evidence. Exclude player chat.
        # PZ writes connection events to *_user.txt. It can delay idle shutdown
        # but cannot establish readiness. History and chat supply neither.
        $source.ActivityEligible=[IO.Path]::GetFileName($path) -notmatch 'chat\.' -and
            ($BeforeLaunch -or [IO.File]::GetCreationTimeUtc($path) -ge $tail.ReadySince)
        $source.ReadyEligible=$source.ActivityEligible -and [IO.Path]::GetFileName($path) -notmatch '_user\.'
        if($anchor){
            [void]$reader.Read(1,1)
            if($reader.Position){$source.History=@{Path=$path;End=$reader.Position}}
        }
        $next[$path]=$source
    }
    foreach($old in $tail.Readers.Keys){
        if(!$next[$old]){
            $removed=$tail.Readers[$old]
            if($removed.ReadyEligible -and $tail.Launch){Reset-DesktopRosterSource $tail $removed}
            Stop-DesktopLogBatch $removed
            $tail.Cancelled=$true
        }
    }
    $tail.Readers=$next
    if($tail.Session){
        $source=@($next.Keys | Select-Object -First 1)
        $state.GameLogSources[$tail.Key]=@{Identity=[string]$source[0]}
    }
}
function Read-DesktopLogs {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $rows=[Collections.Generic.List[object]]::new()
    if($reply.trailing){$rows.AddRange([object[]]$reply.trailing);[void]$reply.Remove('trailing')}
    # Forward lifecycle notices, never command payloads, arguments or debug traces.
    $notice=$null
    while($state.LogQueue.TryDequeue([ref]$notice)){
        if($rows.Count -ge 16 -or $notice -notmatch '^\[[^]]+\]\[(INFO|WARN|ERROR)\]\[ServerManager\] (.+)$'){continue}
        $level=$Matches[1];$text=$Matches[2]
        if($text -notmatch '^\[[^\]]+\] (Started \(PID|Shutdown complete|Graceful shutdown|Safe shutdown|Attempting save command|Save command (sent|failed)|No save method|Restart (initiated|launched))'){continue}
        $rows.Add(@{prefix='';level=$level;text=$text})
    }
    $limit=200
    $readers=0
    foreach($tail in $tails){$readers+=[math]::Max(1,$tail.Readers.Count)}
    $perReader=[math]::Max(1,[math]::Floor(($limit-$rows.Count)/[math]::Max(1,$readers)))
    # Rotate priority so a backlog or newly discovered multi-file stream cannot
    # starve later profiles when a poll reaches its global line budget.
    if($tails.Count -gt 1){$first=$tails[0];$tails.RemoveAt(0);$tails.Add($first)}
    foreach($tail in $tails.ToArray()){
        if($rows.Count -ge $limit){break}
        $pending=$false
        try{
            if(!$tail.Closed){Update-DesktopReaders $tail}
            if($tail.Cancelled){$rows.Add(@{prefix=$tail.Key;level='INFO';text='Log read cancelled after source change.'});$tail.Cancelled=$false}
            $available=$false
            foreach($path in $tail.Readers.Keys){
                if($rows.Count -ge $limit){$pending=$true;break}
                $source=$tail.Readers[$path]
                $reader=$source.Reader
                if(![IO.File]::Exists((LocalPath $path))){
                    if($source.WasPresent -and $source.ReadyEligible -and $tail.Launch){Reset-DesktopRosterSource $tail $source}
                    $source.WasPresent=$false
                    Stop-DesktopLogBatch $source
                    continue
                }
                $source.WasPresent=$true
                $available=$true
                if($tail.Closed -and $source.History){
                    Stop-DesktopLogBatch $source
                    $rows.Add(@{prefix=$tail.Key;level='INFO';text='History cancelled on stop.'})
                    continue
                }
                if($source.Work){
                    if(!$source.Pending.IsCompleted){$pending=$true;continue}
                    try{
                        foreach($row in $source.Work.EndInvoke($source.Pending)){$source.Ready.Enqueue($row)}
                        if($source.History){$source.Ready.Enqueue(@{prefix=$tail.Key;level='INFO';logEvent='resumed';text='History loaded. Live capture resumed.'})}
                    }catch{$source.Ready.Enqueue(@{prefix=$tail.Key;level='ERROR';logEvent='failed';text='Log parsing failed. Resuming capture.'})}
                    finally{$source.Work.Dispose();$source.Work=$null;$source.History=$null}
                }
                if($source.History){
                    Start-DesktopLogBatch $source $tail @()
                    $rows.Add(@{prefix=$tail.Key;level='INFO';logEvent='loading';text='Loading recent log history.'})
                    $pending=$true
                    continue
                }
                $max=[math]::Min([int]$perReader,$limit-$rows.Count)
                # Validate identity before publishing results. While output is
                # backed up, advance by at most the available queue capacity.
                $budget=$max
                $max=[math]::Min($max,[math]::Max(1,200-$source.Ready.Count))
                $lines=$reader.Read(32768,$max)
                if($reader.ResetReason -in 'Replaced','Truncated'){
                    if($source.ReadyEligible -and $tail.Launch){Reset-DesktopRosterSource $tail $source}
                    if($tail.Launch -and $tail.Profile.KnownGame -eq 'Valheim'){
                        $tail.Launch.ValheimNames=@{}
                        $tail.Launch.ValheimSample=$null
                    }
                    Stop-DesktopLogBatch $source
                    $source.Ready.Enqueue(@{prefix=$tail.Key;level='WARN';logEvent='reset';text='Previous log read cancelled. Source changed.'})
                }
                while($source.Ready.Count -and $budget-- -gt 0){$rows.Add($source.Ready.Dequeue())}
                if($lines.Length){Start-DesktopLogBatch $source $tail $lines;$pending=$true}
                foreach($raw in $lines){
                    if(!$tail.Closed){
                        if($tail.Profile.KnownGame -ne 'Hytale' -or
                           ($source.ReadyEligible -and [object]::ReferenceEquals($tail.Launch,$state.RunningServers[$tail.Key]))){
                            Observe-DesktopPlayers $tail.Key $raw $source
                        }
                        if($source.ReadyEligible -and !$tail.ReadyEvidence -and $tail.Launch -and !$tail.Launch.DesktopReadyReported -and
                           [object]::ReferenceEquals($tail.Launch,$state.RunningServers[$tail.Key])){
                            if($tail.Launch.DesktopEdition){
                                if(!$tail.Launch.DesktopStartupObserved -and (Test-DesktopEditionStartup $tail.Launch.DesktopEdition $raw)){
                                    $tail.Launch.DesktopStartupObserved=$true
                                    $script:launcherChecks.Add(@{prefix=$tail.Key;level='INFO';text='The server reported startup. Verify the game port and a matching player connection before inviting players.'})
                                }
                            }elseif(Test-DesktopReadyLine $tail.Profile.KnownGame $raw){
                                $tail.ReadyEvidence=$true
                                $tail.Launch.DesktopReadyEvidence=$true
                            }
                        }
                        # Match GameLogParser's SPT readiness marker only on new session output.
                        if(!$tail.FikaChecked -and $tail.Profile.KnownGame -eq 'SPT' -and $source.ReadyEligible -and
                           $tail.Launch -and [object]::ReferenceEquals($tail.Launch,$state.RunningServers[$tail.Key]) -and
                           $tail.Profile.EnableFikaHeadlessManager -is [bool] -and $tail.Profile.EnableFikaHeadlessManager -and
                           !$tail.Profile.FikaAutoEnableSuppressed -and $state.PriorityLaunchJobs[$tail.Key+':Server'] -and
                           (Test-DesktopReadyLine SPT $raw)){
                            $tail.FikaChecked=$true
                            if(!$state.PriorityLaunchJobs[$tail.Key+':Fika']){
                                $watch=[Diagnostics.Stopwatch]::StartNew()
                                try{
                                    # A preference saved while SPT was starting
                                    # supersedes the launch-time auto-start flag.
                                    LoadProfile $tail.Key $tail.Launch.DesktopRevision -RevisionOnly
                                    $null=Invoke-DesktopFika $tail.Key 'Start'
                                    $rows.Add(@{prefix=$tail.Key;level='INFO';text="SPT reported ready. ECC started Fika in $($watch.ElapsedMilliseconds) ms."})
                                }catch{
                                    $rows.Add(@{prefix=$tail.Key;level='ERROR';text="Fika auto-start failed after $($watch.ElapsedMilliseconds) ms. Check the manager in Fika Headless."})
                                }
                            }
                        }
                        if($tail.Session -and $source.ReadyEligible -and $tail.Launch -and
                           [object]::ReferenceEquals($tail.Launch,$state.RunningServers[$tail.Key])){
                            $null=Update-EccHytaleDeviceAuth $state @{Prefix=$tail.Key;Session=$tail.Session;SourceIdentity=$path;AuthGeneration=$tail.Session;Line=$raw;IsHistory=$false;AuthLive=$true}
                        }
                    }
                }
                if($reader.BacklogBytes -or $reader.BufferedChars -or $source.Ready.Count){$pending=$true}
            }
            if(!$available -and !$tail.Missing -and $rows.Count -lt $limit){$rows.Add(@{prefix=$tail.Key;level='WARN';logEvent='missing';text='Log source missing. Waiting for the file.'})}
            if($available -and ($tail.Missing -or $tail.Warned) -and $rows.Count -lt $limit){$rows.Add(@{prefix=$tail.Key;level='INFO';logEvent='resumed';text='Log reads resumed.'})}
            $tail.Missing=!$available
            $tail.FeedAvailable=$available
            $tail.Warned=$false
        }catch{
            $tail.FeedAvailable=$false
            if(!$tail.Warned -and $rows.Count -lt $limit){$rows.Add(@{prefix=$tail.Key;level='WARN';text='Log reader unavailable. Check the local path, file size and permissions.'})}
            $tail.Warned=$true
        }
        if(!$state.PriorityLaunchJobs.ContainsKey($tail.Key+':Server')){$tail.Closed=$true}
        if($tail.Closed -and (!$pending -or ++$tail.Drains -gt 20)){
            foreach($source in $tail.Readers.Values){Stop-DesktopLogBatch $source}
            [void]$tails.Remove($tail)
        }
    }
    $rows.ToArray()

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Read-DesktopLogs' $eccSpan $eccFailed}
    }
}
$script:uncertain=@{}
$script:stopRows=@{}
function Get-DesktopOwnerPath([string]$key){
    if($key -notmatch '^[A-Z0-9_-]{1,32}$'){Refuse 'Invalid ownership prefix.'}
    LocalPath ([IO.Path]::Combine($Root,'Config','DesktopOwners',($key+'.json')))
}
function Save-DesktopOwnerReceipt([string]$key,[object[]]$members){
    if(!$members.Count){return}
    # The server worker can outlive profile edits made by other processes.
    Assert-EccPortableStorage $Root
    $path=Get-DesktopOwnerPath $key
    $directory=[IO.Path]::GetDirectoryName($path)
    $name=[IO.Path]::GetFileName($path)
    [void][IO.Directory]::CreateDirectory($directory)
    $records=@(foreach($member in $members){@{pid=[int]$member.Pid;birth=[string]$member.StartedUtc}})
    $json=ConvertTo-Json -InputObject $records -Compress
    if([IO.File]::Exists($path)){
        $current=[Ecc.ConfigFiles]::Read($path,$null)
        [void][Ecc.ConfigFiles]::Save($directory,$name,$json,$current.Hash,65001,$current.Bom,$null)
    }
    else{[void][Ecc.ConfigFiles]::Create($directory,$name,$json,$null)}
}
function Save-DesktopDetachedOwners {
    $failed=@();$identities=@{}
    foreach($binding in @($state.PriorityLaunchJobs.Keys)){
        if($binding -notmatch '^([a-z0-9_-]+):(Server|Fika)$'){continue}
        $key=$Matches[1]
        try{$identities[$key]=@($state.PriorityLaunchJobs[$binding].Owner.Snapshot())+@($identities[$key] | Where-Object {$_})}
        catch{$failed+=$key}
    }
    foreach($key in $identities.Keys){
        if($key -in $failed){continue}
        try{Save-DesktopOwnerReceipt $key $identities[$key]}
        catch{$failed+=$key}
    }
    if($failed.Count){Refuse ('Could not preserve process identities for '+($failed -join ', '))}
}
function Assert-DesktopNoPreviousOwner([string]$key,$candidate=$null){
    $path=Get-DesktopOwnerPath $key
    if(![IO.File]::Exists($path)){return}
    $records=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($path)) -ErrorAction Stop
    if(!$records){Refuse 'Cannot verify prior ownership. Check the desktop journal.'}
    foreach($record in $records){
        if($record.pid -le 0 -or [long]$record.birth -le 0){Refuse 'Invalid previous ownership record.'}
        try{$proc=[Diagnostics.Process]::GetProcessById($record.pid)}
        catch [ArgumentException]{continue}
        try{
            $birth=$proc.StartTime.ToUniversalTime().Ticks
            if(($birth-($birth%10L)) -eq [long]$record.birth){
                Refuse "An earlier game or launcher (PID $($record.pid)) is still open. Close it before starting again."
            }
        }finally{$proc.Dispose()}
    }
}
function Invoke-DesktopHytaleStatus($key,$entry,$prompt,$now){
    if(!$prompt -or $entry.ShutdownIssue -or $state.AppClosing -or $state.StopMonitor -or
       $script:stopRows[$key] -or ($entry.AuthNext -and $now -lt $entry.AuthNext)){return}
    if(!$entry.AuthNext){$entry.AuthNext=$now.AddSeconds(5);return}
    $entry.AuthNext=$now.AddSeconds(5)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $script:launcherChecks.Add(@{prefix=$key;level='DEBUG';text='Checking pending Hytale device approval for the owned process.'})
    try{
        $sent=& $state.DesktopAuthSend $key '/auth status'
        if($sent.outcome -ne 'adapter_returned'){throw 'Unconfirmed'}
        if(!$entry.AuthPolling){
            $script:launcherChecks.Add(@{prefix=$key;level='CONTEXT';text='Hytale login is pending. Checking approval every five seconds until completion or expiry.'})
        }
        $entry.AuthPolling=$true
    }catch{
        $entry.AuthNext=$now.AddSeconds(20)
        $script:launcherChecks.Add(@{prefix=$key;level='ERROR';text='Hytale did not accept the login status check. Check the server console. Retrying in 20 seconds.'})
    }finally{
        $script:launcherChecks.Add(@{prefix=$key;level='PERF';text=('Login status request took {0:N1} ms.' -f $clock.Elapsed.TotalMilliseconds)})
    }
}
function Snapshot {
    if($state.FailedPriorityLaunches.Count){Refuse 'A failed native launch still has unresolved ownership.'}
    if($state.PriorityLaunchJobs.Count -and !$script:stopRows.Count -and [datetime]::UtcNow -ge $script:priorityPoll){
        $script:priorityPoll=[datetime]::UtcNow.AddSeconds(2)
        Invoke-EccPriorityDescendantCycle $state -NativeJobsOnly
        $check=$state.PriorityDescendantStatus
        if($check.Considered -or $check.Failure -ne $script:priorityFailure){
            $script:priorityFailure=$check.Failure
            $script:launcherChecks.Add(@{prefix='';level='DEBUG';text="Priority checks considered $($check.Considered) owned children and deferred $($check.Deferred)."})
            $script:launcherChecks.Add(@{prefix='';level='CONTEXT';text="Applied saved launch priorities to $($check.Applied) new child processes."})
            if($check.Failure){$script:launcherChecks.Add(@{prefix='';level='ERROR';text="Child priority check failed. $($check.Failure)"})}
            $script:launcherChecks.Add(@{prefix='';level='PERF';text=('Owned child priority check took {0:N2} ms.' -f $check.ElapsedMs)})
        }
    }
    foreach($binding in @($state.PriorityLaunchJobs.Keys)){
        if($binding -match '^([a-z0-9_-]+):Fika$'){
            $ownerKey=$Matches[1]
            if(!$state.PriorityLaunchJobs[$ownerKey+':Server']){
                if(!(Stop-FikaHeadlessManager -Prefix $ownerKey -SharedState $state)){Refuse 'Fika shutdown after server exit was not confirmed.'}
            }
            continue
        }
        if($binding -notmatch '^([a-z0-9_-]+):Server$'){continue}
        $key=$Matches[1]
        # Status polls must not dispose the job while the stop owner is using it.
        if($script:stopRows[$key]){
            $script:stopRows[$key]
            continue
        }
        try{$status=& $manager {param($k) _GetNativeServerStatus -Prefix $k} $key}catch{
            $status=$null
            if(!$script:uncertain[$key]){
                $script:launcherChecks.Add(@{prefix=$key;level='ERROR';text="Process identity check failed ($($_.Exception.GetType().Name)). ECC will recheck without issuing server commands."})
            }
        }
        if($null -eq $status -or $status.RunningKnown -eq $false){
            if(!$script:uncertain[$key]){
                $script:launcherChecks.Add(@{prefix=$key;level='WARN';text='Server ownership uncertain. Automatic actions paused for this profile.'})
                $script:uncertain[$key]=$true
            }
            $pendingRow=@{prefix=$key;unknown=$true;online=$false;pid=0;started=0;launcherStarting=($status.LauncherStarting -eq $true)}
            $pendingLaunch=$state.RunningServers[$key]
            if($pendingRow.launcherStarting -and $pendingLaunch.StartTime -is [datetime]){
                $pendingRow.launchStarted=([datetimeoffset]$pendingLaunch.StartTime).ToUnixTimeMilliseconds()
                $pendingRow.profileRevision=$pendingLaunch.DesktopRevision
            }
            $pendingRow
            continue
        }
        $script:uncertain.Remove($key)
        if(!$status.Running){Set-DesktopCrashExit $key;continue}
        $entry=$state.RunningServers[$key]
        # The session clock follows the launcher. Recovery must instead match each
        # kernel job member to its own birth, even after the wrapper has exited.
        $roles=$entry.DesktopRoleView
        $owners=@(
            foreach($member in $roles.Members){
                @{pid=[int]$member.Pid;birth=[long]$member.StartedUtc;game=($member.Pid -in $roles.Games.Pid)}
            }
            $headless=$state.PriorityLaunchJobs[$key+':Fika']
            if($headless){
                foreach($member in $headless.Owner.Snapshot()){
                    @{pid=[int]$member.Pid;birth=[long]$member.StartedUtc;game=$false}
                }
            }
        )
        if($entry.DesktopRoleView.Pending){
            @{prefix=$key;online=$false;launcherPending=$true;pid=0;started=0;recoveryOwners=$owners
              launcherPids=@($entry.DesktopRoleView.Launchers|ForEach-Object {$_.Pid})
              launcherMessage='Game exited. A launcher remains open. Check its console and any backups before starting again.'}
            continue
        }
        $row=@{prefix=$key;online=$true;pid=[int]$entry.Pid;started=([DateTimeOffset]$entry.StartTime).ToUnixTimeMilliseconds()}
        $row.recoveryOwners=$owners
        $row.profileRevision=$entry.DesktopRevision
        $row.knownGame=[string]$state.Profiles[$key].KnownGame
        if($entry.DesktopEdition){
            $row.editionId=$entry.DesktopEdition.id
            $row.startupObserved=[bool]$entry.DesktopStartupObserved
        }
        $row.autoRestart=[bool]$state.Profiles[$key].EnableAutoRestart
        $row.gamePids=@($entry.DesktopRoleView.Games|ForEach-Object {$_.Pid})
        # Launchers can outlive the game. Preserve exact child birth ticks as
        # text so JavaScript never rounds them during a confirmation.
        $members=[string[]]@(foreach($game in $roles.Games){"$($game.Pid):$($game.StartedUtc)"})
        if($members.Length -gt 1){[Array]::Sort($members)}
        $row.gameIdentity=$members -join ','
        if($entry.DesktopGameIdentity -and $entry.DesktopGameIdentity -cne $row.gameIdentity){
            # A surviving wrapper is not evidence about a replacement child.
            $entry.DesktopRoster=$entry.DesktopIdle=$entry.DesktopObserved=$entry.DesktopWhoWorlds=$null
            $entry.DesktopReadyConfirmed=$entry.DesktopReadyEvidence=$false
            $entry.DesktopReadyReported=$true
            $entry.DesktopActivityAt=[datetime]::UtcNow
            if($script:desktopRosters){$script:desktopRosters.Remove($key)}
        }
        $entry.DesktopGameIdentity=$row.gameIdentity
        $fresh=Test-DesktopFreshRoster $entry ([datetime]::UtcNow) -Display
        $row.joinable=[bool]($entry.DesktopReadyConfirmed -and ($row.knownGame -ne 'Palworld' -or $fresh))
        $row.starting=[bool]($entry.DesktopReadyDeadline -and !$entry.DesktopReadyReported -and !$entry.DesktopReadyConfirmed)
        $row.readyExpired=[bool]($entry.DesktopReadyReported -and !$entry.DesktopReadyConfirmed)
        if($entry.ShutdownIssue){$row.shutdown=$entry.ShutdownIssue}
        if($entry.ServerLogPath -and $state.Profiles[$key].KnownGame -eq 'Minecraft'){$row.observationPath=$entry.ServerLogPath}
        if($fresh){
            $row.rosterComplete=$entry.DesktopRoster.Observed -ge $entry.StartTime
            $row.players=$entry.DesktopRoster.Count
            $row.playersObserved=([datetimeoffset]$entry.DesktopRoster.Observed).ToUnixTimeMilliseconds()
            $row.playersUntil=([datetimeoffset]$entry.DesktopRoster.Until).ToUnixTimeMilliseconds()
        }
        if($entry.ValheimSample -and $entry.ValheimSample.Observed -ge $entry.StartTime -and
           $entry.ValheimSample.Observed -le [datetime]::UtcNow -and $entry.ValheimSample.Until -gt [datetime]::UtcNow){
            $row.rosterComplete=$false
            $row.players=$entry.ValheimSample.Count
            $row.playersObserved=([datetimeoffset]$entry.ValheimSample.Observed).ToUnixTimeMilliseconds()
            $row.playersUntil=([datetimeoffset]$entry.ValheimSample.Until).ToUnixTimeMilliseconds()
        }
        Add-DesktopPlayerStatus $row $entry
        Add-DesktopRoutineStatus $key $row
        if($state.Profiles[$key].KnownGame -eq 'Hytale'){
            $prompt=Get-EccHytaleDevicePrompt $state $key
            $summary=Get-EccHytaleServerLoginSummary $state $key
            $row.login=@{state=$summary.State;text=$summary.Text;joinable=($summary.State -eq 'Succeeded' -and (Test-EccHytaleJoinable $state $key))}
            $row.joinable=$row.joinable -and $row.login.joinable
            if($prompt -and $summary.State -eq 'Pending' -and !$row.login.joinable){
                Invoke-DesktopHytaleStatus $key $entry $prompt ([datetime]::UtcNow)
            }else{$entry.AuthNext=$null;$entry.AuthPolling=$false}
            if($prompt){
                $row.device=@{url=$prompt.Url;code=$prompt.Code}
                if($prompt.ExpiresUtc){$row.device.expires=([DateTimeOffset]$prompt.ExpiresUtc).ToUnixTimeMilliseconds()}
            }
        }
        $row
    }
}
function AssertCommandOwner($key){
    $profile=$state.Profiles[$key]
    $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
    # Check the same endpoint and defaults as the transport immediately before
    # dispatch. An absent listener cannot prove that this job owns the port.
    if($profile.SaveMethod -eq 'rest'){Assert-DesktopListener $owner $profile Rest 8212}
    if('SatisfactoryApi' -in @($profile.StopMethod,$profile.SaveMethod)){
        Assert-DesktopListener $owner $profile SatisfactoryApi 7777
    }
    if($profile.KnownGame -eq '7DaysToDie' -and $profile.EccDesktop.protocol -eq 'Telnet'){
        Assert-DesktopListener $owner $profile Telnet 8081
    }
}
function Invoke-DesktopFika($key,$op){
    $profile=$state.Profiles[$key]
    if($profile.KnownGame -ne 'SPT'){Refuse 'Fika requires an SPT profile.'}
    $binding=$key+':Fika'
    & $manager {param($s,$k) Assert-EccDesktopFikaOwner $s $k} $state $key
    if($op -eq 'Start'){
        $owned=& $manager {param($k,$p,$entry) Test-EccDesktopShutdownTarget $k $p $entry} $key $profile $state.RunningServers[$key]
        if(!$owned){Refuse 'Wait for an owned SPT server before starting Fika.'}
        $path=LocalPath (Join-Path $profile.FolderPath 'FikaHeadlessManager.exe')
        if(![IO.File]::Exists($path)){Refuse 'Fika Headless Manager was not found in the SPT folder.'}
        $manual=$profile.Clone()
        $manual.EnableFikaHeadlessManager=$true
        $manual.FikaAutoEnableSuppressed=$false
        $ok=& $manager {param($k,$p,$s) Start-FikaHeadlessManager -Prefix $k -Profile $p -SharedState $s} $key $manual $state
        if(!$ok){Refuse 'ECC could not start Fika Headless Manager.'}
    }elseif($op -eq 'Stop'){
        if(!$state.PriorityLaunchJobs[$binding]){Refuse 'This session does not own a Fika process.'}
        if(!(Stop-FikaHeadlessManager -Prefix $key -SharedState $state)){Refuse 'Fika shutdown was not confirmed.'}
    }elseif($op -ne 'Status'){Refuse 'Unknown Fika request.'}
    $job=$state.PriorityLaunchJobs[$binding]
    @{pids=@(if($job){foreach($member in $job.Owner.Snapshot()){$member.Pid}})}
}
$script:deferredRestarts=@{}
function Execute($request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($request.action -eq 'Status'){
        # An online agent approval must match the saved bytes as well as the
        # launch revision in Snapshot. Ordinary status polls remain disk-free.
        if($request.agentReview){LoadProfile $request.prefix $request.profileRevision -RevisionOnly}
        return
    }
    if($request.action -eq 'CancelRecovery'){
        $key=[string]$request.prefix
        if($key -notmatch '^[a-z0-9_-]{1,32}$' -or !$script:crashWatches[$key].Pending -or
           $request.started -ne ([DateTimeOffset]$script:crashWatches[$key].Pending.DueAt).ToUnixTimeMilliseconds()){Refuse 'Recovery changed. Refresh status.'}
        Suspend-DesktopCrashWatch $key
        $script:launcherChecks.Add(@{prefix=$key;level='INFO';text='Operator cancelled the pending crash recovery.'})
        return
    }
    if($request.action -notin 'Start','Stop','Restart','Send','Players','Fika','Transport','Preflight','Priority' -or $request.prefix -notmatch '^[a-z0-9_-]{1,32}$'){Refuse 'Invalid server action.'}
    $key=$request.prefix.ToUpperInvariant()
    if($script:deferredRestarts.ContainsKey($key)){Refuse 'A verified restart is already waiting for its launch deadline.'}
    if($script:stopRows[$key]){Refuse 'Shutdown is in progress for this server. Follow the save and exit progress in Server Control.'}
    $current=@(Snapshot | Where-Object prefix -eq $key)
    if($current.Count -and $current[0].unknown){Refuse 'Server ownership could not be verified.'}
    if($current.Count -and $current[0].launcherPending){Refuse $current[0].launcherMessage}
    if($current.Count -and $current[0].shutdown.phase -in 'timeout','failed' -and $request.action -in 'Stop','Restart'){
        Refuse 'Previous shutdown remains unresolved. No save or stop was repeated. Check the game console.'
    }
    if($request.action -in 'Start','Preflight'){
        if($current.Count){Refuse 'This server is already running.'}
        if($request.action -eq 'Preflight'){
            $candidate=LoadProfile $key $request.profileRevision
            Assert-EccLaunchJava $candidate
            Assert-DesktopPzLaunch $candidate
            Assert-DesktopSpecialLaunch $candidate
            if($candidate.EditionId -or $candidate.KnownGame -in 'Ark','Rust','Terraria' -or $candidate.Executable -match '(^|[\\/])bedrock_server\.exe$'){
                $preflight=Assert-EccEditionIdentity -Profile $candidate -Launch -PassThru
                & $manager {param($plan) Assert-EccEditionPortsFree $plan} $preflight
            }
            if($request.requiredGame -and $candidate.KnownGame -cne $request.requiredGame){
                Refuse 'The selected profile does not match the requested game.'
            }
            Assert-DesktopNoPreviousOwner $key $candidate
            if($candidate.WorkingDirectory -and ![IO.Directory]::Exists($candidate.WorkingDirectory)){
                Refuse 'Saved working directory is missing. Review the launcher settings.'
            }
            $reply.result=@{eligible=$true}
            return
        }
        Assert-DesktopNoPreviousOwner $key
    }else{
        if($current.Count -ne 1 -or $current[0].pid -ne $request.pid -or $current[0].started -ne $request.started){
            Refuse 'Server process changed. Refresh its status before trying again.'
        }
        if($request.action -in 'Stop','Restart','Priority' -and
           (($current[0].gameIdentity -and $request.gameIdentity -isnot [string]) -or
            $request.gameIdentity -cne $current[0].gameIdentity)){
            Refuse 'The game under this launcher changed. Refresh Server Control and confirm the new game before stopping it.'
        }
    }
    if($request.action -eq 'Priority'){
        $saved=LoadProfile $key $request.profileRevision
        $priority=[string]$saved.ProcessPriority
        if($priority -ne $request.mode){Refuse 'Saved priority changed. Review the profile before applying.'}
        if($priority -eq 'RealTime' -and $request.op -cne 'ConfirmRealtime'){Refuse 'Confirm Realtime before applying.'}
        # Pinned launch paths, transports and lifecycle settings must not change.
        $state.Profiles[$key].ProcessPriority=$priority
        $plan=New-EccPriorityApplyRequest $state $key $priority -RealTimeConfirmed:($request.op -ceq 'ConfirmRealtime')
        $applied=Invoke-EccLiveProcessPriority $state $plan
        if(!$applied.Success){
            $missing=@($applied.Rows|Where-Object {$_.Failure -like 'No recorded baseline*'}).Count
            if($missing){$applied.Message+=" $missing target(s) have no tracked baseline. Their priority was left unchanged."}
            $script:launcherChecks.Add(@{prefix=$key;level='ERROR';text=$applied.Message})
        }
        $reply.result=@{success=$applied.Success;message=$applied.Message;outcome=$applied.Outcome;applied=$applied.Applied;failed=$applied.Failed}
        return
    }
    if($request.action -in 'Transport','Players','Send'){
        $launch=$state.RunningServers[$key]
        if(!$launch -or !$current[0].online -or $current[0].shutdown -or
           $request.gameIdentity -isnot [string] -or !$request.gameIdentity -or
           ![string]::Equals($request.gameIdentity,$current[0].gameIdentity,[StringComparison]::Ordinal)){
            Refuse 'Refresh the running game before sending a command or querying players.'
        }
    }
    if($request.action -eq 'Fika'){$reply.result=Invoke-DesktopFika $key $request.op;return}
    if($request.action -eq 'Send'){
        # Keep the launch transport pinned. A recently edited UI may also hold
        # the current saved revision (e.g. after applying a priority change).
        # Only that slower path needs disk validation on the worker.
        if($request.profileRevision -cne $state.RunningServers[$key].DesktopRevision){
            if(!$request.profileRevision){Refuse 'Reload the saved profile before sending.'}
            LoadProfile $key $request.profileRevision -RevisionOnly
        }
    }
    if($request.action -in 'Send','Transport','Players'){
        $answer=switch($request.action){
            Send {Send-DesktopServerMessage $key $request}
            Players {Get-DesktopPlayers $key $request}
            Transport {Test-DesktopTransport $key $request}
        }
        $after=@(Snapshot | Where-Object prefix -eq $key)
        if($after.Count -ne 1 -or !$after[0].online -or $after[0].unknown -or $after[0].shutdown -or
           $after[0].pid -ne $request.pid -or $after[0].started -ne $request.started -or
           $after[0].gameIdentity -cne $request.gameIdentity -or
           ![object]::ReferenceEquals($launch,$state.RunningServers[$key])){
            $launch.DesktopRoster=$null
            Refuse 'The game changed during the request. The reply was discarded. Check delivery before repeating a command.'
        }
        $reply.result=$answer
        if($request.action -eq 'Players' -and $launch.DesktopRoster -and !$answer.pending){
            $launch.DesktopRoster.Names=@($answer.players)
        }
        return
    }
    # Stop uses the settings pinned at launch. A later profile edit cannot
    # redirect a running server's shutdown to a different port or command.
    if($request.action -in 'Stop','Restart' -and $state.Profiles[$key].KnownGame -eq 'Satisfactory' -and
       $state.Profiles[$key].StopMethod -ne 'SatisfactoryApi'){
        Refuse 'Satisfactory requires API Shutdown. No console stop or save command was sent.'
    }
    if($request.action -in 'Stop','Restart' -and $state.Profiles[$key].StopMethod -eq 'manual'){
        Refuse 'Manual shutdown required. Save and exit through the game and verify it is offline before starting again.'
    }
    if($request.action -ne 'Stop'){
        $profile=LoadProfile $key $request.profileRevision
        Assert-EccLaunchJava $profile
        Assert-DesktopPzLaunch $profile
        Assert-DesktopSpecialLaunch $profile
    }
    if($request.action -eq 'Restart'){
        $delay=if($null -eq $profile.RestartDelaySeconds){10}else{[int]$profile.RestartDelaySeconds}
        if($delay -lt 0 -or $delay -gt 300){Refuse 'Review the restart delay in Server Manager before restarting.'}
    }
    if($request.action -ne 'Start'){
        AssertCommandOwner $key
        $automatic=$request.requireEmpty -or $request.requireRoster
        if($automatic){
            $checkedEntry=$state.RunningServers[$key]
            Assert-DesktopAutomaticRoster $key $checkedEntry $request
            $checkedRoster=$checkedEntry.DesktopRoster
        }
        if($state.PriorityLaunchJobs[$key+':Fika']){[void](Invoke-DesktopFika $key 'Stop')}
        Suspend-DesktopCrashWatch $key
        $ownedEntry=$state.RunningServers[$key]
        if($automatic){
            if(![object]::ReferenceEquals($checkedEntry,$ownedEntry) -or ![object]::ReferenceEquals($checkedRoster,$ownedEntry.DesktopRoster)){
                Refuse 'The server or roster changed before shutdown.'
            }
            Assert-DesktopAutomaticRoster $key $ownedEntry $request
            if($state.Profiles[$key].KnownGame -eq 'ProjectZomboid' -and $ownedEntry.DesktopRoster.Count -gt 0 -and
               (!$request.pzWarnings -or !(Test-DesktopRoutineWarnings $key $ownedEntry))){
                Refuse 'Player warnings could not be confirmed for this restart. Wait for an empty server.'
            }
        }
        # Test-EccDesktopShutdownTarget compares this again before the save and
        # after its wait. Never replace a prior stop's identity on a retry.
        if(!$ownedEntry.DesktopStopIdentity -and $current[0].gameIdentity){$ownedEntry.DesktopStopIdentity=$current[0].gameIdentity}
        $script:stopRows[$key]=$current[0].Clone()
        try{
            if($automatic){$ownedEntry.DesktopAutomaticGuard=@{Roster=$checkedRoster;Count=$checkedRoster.Count;Observed=$checkedRoster.Observed;Identity=$current[0].gameIdentity}}
            if($request.maintenance){$stopped=Stop-GameServer -Prefix $key -Maintenance}
            else{$stopped=Stop-GameServer -Prefix $key}
        }catch{
            $last=$script:stopRows[$key].shutdown
            $timedOut=$_.Exception.Message -like 'Shutdown still pending after *'
            $ownedEntry.ShutdownIssue=@{
                phase=$(if($timedOut){'timeout'}else{'failed'})
                elapsed=[int]$last.elapsed;seconds=[int]$last.seconds
                message=$(if($timedOut){'Exit timed out. Check the game console and any backups. ECC is monitoring for exit without repeating the stop.'}else{'Exit not confirmed. Check the game console and Desktop Journal. ECC will not repeat this stop.'})
            }
            throw
        }finally{$ownedEntry.Remove('DesktopAutomaticGuard');$script:stopRows.Remove($key)}
        $remaining=@(Snapshot | Where-Object prefix -eq $key)
        if($stopped -ne $true -or ($remaining.Count -and !$remaining[0].launcherPending)){Refuse 'Shutdown was not confirmed.'}
        foreach($tail in $tails){if($tail.Key -eq $key){$tail.Closed=$true}}
        if($request.action -eq 'Stop'){return}
        if($remaining.Count){Refuse 'Game exited. Restart blocked while the launcher remains open.'}
        if($delay -gt 0){
            # Release the process gate and game-file lease. Only the host holds
            # this one-use continuation. Revalidate the revision on resume.
            $reply.deferred=@{prefix=$key;token=[guid]::NewGuid().ToString('N');due=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()+1000L*$delay;delay=$delay}
            $script:deferredRestarts[$key]=@{Ticket=$reply.deferred;Ready=[Diagnostics.Stopwatch]::GetTimestamp()+[Diagnostics.Stopwatch]::Frequency*$delay;Revision=$request.profileRevision;Discord=$discordAction}
            return
        }
        $profile=LoadProfile $key $request.profileRevision
        Assert-EccLaunchJava $profile
        Assert-DesktopPzLaunch $profile
        Assert-DesktopSpecialLaunch $profile
    }
    # Drain an old stream before reuse so it cannot read the next launch twice.
    if($tails.Where({$_.Key -eq $key}).Count){
        $reply.trailing=@(Read-DesktopLogs)
        foreach($previous in $tails.ToArray()){if($previous.Key -eq $key){
            foreach($source in $previous.Readers.Values){Stop-DesktopLogBatch $source}
            [void]$tails.Remove($previous)
        }}
    }
    $state.Profiles[$key]=$profile
    $secrets=@{}
    foreach($field in $profile.Keys){if($field -match 'password|secret|token|apikey'){$secrets[$field]=$profile[$field]}}
    $tail=@{Profile=$profile;Key=$key;Runtime=$profile.ServerLogPath;Readers=@{};Drains=0;Secrets=$secrets}
    $tail.ReadySince=[datetime]::UtcNow
    try{Update-DesktopReaders $tail -BeforeLaunch}catch{}
    $started=Start-GameServer -Prefix $key -FromEccButton
    if($started -is [string] -and $started -eq 'already_running'){Refuse 'A matching process already exists outside this session. ECC did not take ownership.'}
    if($started -ne $true){Refuse 'Server launch failed. Check the profile, memory limits and launcher.'}
    $tail.Runtime=$state.RunningServers[$key].ServerLogPath
    $state.RunningServers[$key].DesktopRevision=$request.profileRevision
    $tail.Launch=$state.RunningServers[$key]
    $tail.Launch.DesktopReadyDeadline=([datetime]$tail.Launch.StartTime).ToUniversalTime().AddSeconds((& $manager {param($p) _GetProfileStartupTimeoutSeconds $p} $profile))
    if($tail.Profile.KnownGame -eq 'Hytale'){
        $tail.Session=Get-EccHytaleDeviceSession $state $key
        $state.HytaleAuthGenerations[$key]=$tail.Session
    }
    $tail.Rescan=[datetime]::MinValue
    $tails.Add($tail)
    # A verified wrapper may need time to spawn the game. Accept the launch
    # once, while Snapshot keeps commands blocked until it verifies the child.
    if(!@(Snapshot | Where-Object {$_.prefix -eq $key -and ($_.online -or $_.launcherStarting)}).Count){
        Refuse 'The launched process exited or could not be verified. Check the selected server executable and launcher output before retrying.'
    }
    Register-DesktopCrashWatch $key $request.profileRevision

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Execute' $eccSpan $eccFailed}
    }
}
$Root=LocalPath $Root
$modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
$compiled=Join-Path $PSScriptRoot 'Host\bin\Portable\Ecc.ProfileTypes.dll'
[void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes($compiled))
if(!('Ecc.BoundedLogReader' -as [type])){Add-Type -LiteralPath (Join-Path $modules BoundedLogReader.cs)}
Import-Module (Join-Path $modules ProfileManager.psm1) -DisableNameChecking
if($ArchiveSearch){
    # Isolated worker. No server initialization, ownership changes or launch actions.
    $q=ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())
    if($q.prefix -cnotmatch '^[A-Z0-9_-]{1,32}$' -or $q.revision -notmatch '^[a-f0-9]{64}$'){throw 'Invalid profile.'}
    $from=[datetime]::ParseExact($q.from,'yyyy-MM-dd',[cultureinfo]::InvariantCulture)
    $through=[datetime]::ParseExact($q.through,'yyyy-MM-dd',[cultureinfo]::InvariantCulture)
    if($through -lt $from -or ($through-$from).Days -gt 30){throw 'Invalid range.'}
    $p=LoadProfile $q.prefix $q.revision
    $patterns=@()
    $folders=@()
    $capture=$p.CaptureOutput -or $p.LaunchArgs -match '\$LOGFILE' -or $p.DisableFileTail -or (!$p.ServerLogPath -and $p.LogStrategy -notin 'NewestFile','PZSessionFolder','SPTSessionFolder')
    if($capture){
        $folders+=LocalPath ([IO.Path]::Combine($Root,'Logs','ServerControl'))
        $patterns+=($q.prefix+'-*.log')
    }elseif($p.ServerLogPath -and $p.ServerLogPath -notmatch '\$LOGFILE'){
        $folders+=[IO.Path]::GetDirectoryName($p.ServerLogPath)
        $patterns+=[IO.Path]::GetFileName($p.ServerLogPath)
    }elseif($p.ServerLogRoot){
        $folders+=$p.ServerLogRoot
        if($p.LogStrategy -eq 'PZSessionFolder'){
            $patterns+=@($p.ServerLogFileDebug,$p.ServerLogFileUser,$p.ServerLogFileChat,'DebugLog-server.txt','*_DebugLog-server.txt','*_user.txt','*_chat.txt')
        }elseif($p.ServerLogFile -and $p.ServerLogFile -ne '$LOGFILE'){$patterns+=$p.ServerLogFile}
        else{$patterns+='*.log'}
    }
    $limited=$false
    $seen=0
    $files=[Collections.Generic.List[object]]::new()
    for($i=0;$i -lt $folders.Count;$i++){
        $dir=[IO.DirectoryInfo]::new((LocalPath $folders[$i]))
        if(!$dir.Exists){continue}
        foreach($entry in $dir.EnumerateFileSystemInfos()){
            if(++$seen -gt 4096){$limited=$true;break}
            if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
            if($entry -is [IO.DirectoryInfo]){
                if(!$i -and $p.LogStrategy -in 'PZSessionFolder','SPTSessionFolder'){$folders+=$entry.FullName}
                continue
            }
            $base=$entry.Name -replace '\.\d{1,5}$',''
            if($capture -and $base -notmatch ('^'+[regex]::Escape($q.prefix)+'-[a-f0-9]{32}\.log$')){continue}
            foreach($pattern in $patterns){
                if($pattern -match '^[^/\\:\[\]]+\.(log|txt)$' -and $base -like $pattern){
                    $files.Add($entry);break
                }
            }
        }
        if($limited){break}
    }
    $rows=[Collections.Generic.List[object]]::new()
    $bytes=0
    $scanned=0
    $chars=0
    $fallback=0
    if($files.Count -gt 64){$limited=$true}
    :scan foreach($entry in ($files | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 64)){
        $stream=[IO.File]::Open((LocalPath $entry.FullName),'Open','Read','ReadWrite, Delete')
        try{
            $probe=[IO.StreamReader]::new($stream,[Text.Encoding]::UTF8,$true,1024,$true)
            try{[void]$probe.Peek();$enc=$probe.CurrentEncoding}finally{$probe.Dispose()}
            $end=$stream.Length
            $start=[math]::Max([long]0,$end-2MB)
            $start-=$start%4
            if($start){$limited=$true}
            if(($bytes+$end-$start) -gt 8MB){$limited=$true;break scan}
            $stream.Position=$start
            $buffer=[byte[]]::new($end-$start)
            for($n=0;$n -lt $buffer.Length;$n+=$read){
                $read=$stream.Read($buffer,$n,$buffer.Length-$n)
                if(!$read){throw 'Log changed.'}
            }
            $bytes+=$buffer.Length
        }finally{$stream.Dispose()}
        # Walk backwards without materializing an array for newline-heavy logs.
        $chunk=$enc.GetString($buffer).TrimStart([char]0xfeff)
        $match=[regex]::Match($chunk,'[^\r\n]+',[Text.RegularExpressions.RegexOptions]::RightToLeft)
        for(;$match.Success;$match=$match.NextMatch()){
            if($start -and !$match.Index){break}
            if(++$scanned -gt 25000 -or $rows.Count -ge 500){$limited=$true;break scan}
            if($match.Length -gt 32768){$limited=$true;continue}
            $raw=$match.Value
            $stamp=$entry.LastWriteTime
            $parsed=$false
            if($raw -match '^\s*\[?(\d{4}-\d\d-\d\d)(?:[ T](\d\d:\d\d:\d\d))?'){
                $date=$Matches[1]+' '+$(if($Matches[2]){$Matches[2]}else{'00:00:00'})
                $candidate=[datetime]::MinValue
                $parsed=[datetime]::TryParseExact($date,'yyyy-MM-dd HH:mm:ss',[cultureinfo]::InvariantCulture,'None',[ref]$candidate)
                if($parsed){$stamp=$candidate}
            }
            if($stamp.Date -lt $from -or $stamp.Date -gt $through){continue}
            $line=Invoke-DesktopLogBatch $q.prefix $p $null @($raw)
            if(!$line -or $line.text.IndexOf([string]$q.query,[StringComparison]::OrdinalIgnoreCase) -lt 0){continue}
            $chars+=$line.text.Length
            if($chars -gt 512KB){$limited=$true;break scan}
            if(!$parsed){$fallback++}
            $rows.Add(@{time=$stamp.ToString('yyyy-MM-dd HH:mm:ss',[cultureinfo]::InvariantCulture);level=$line.level;message=$line.text;fileDate=!$parsed})
        }
    }
    $rows.Reverse()
    [Console]::WriteLine((ConvertTo-Json -InputObject @{rows=$rows;limited=$limited;fallback=$fallback;bytes=$bytes} -Depth 5 -Compress))
    return
}
$manager=Import-Module (Join-Path $modules ServerManager.psm1) -DisableNameChecking -PassThru
Import-Module (Join-Path $modules ProcessPriority.psm1) -DisableNameChecking
Import-Module (Join-Path $modules PriorityDescendants.psm1) -DisableNameChecking
$script:priorityPoll=[datetime]::MinValue
$script:priorityFailure=''
$state=[hashtable]::Synchronized(@{Root=$Root;Profiles=@{};Settings=@{};LogQueue=[Collections.Concurrent.ConcurrentQueue[string]]::new()})
$state.DesktopTrackLaunch=$true
$state.DesktopLauncherNotice={
    param($key,$level,$message)
    $script:launcherChecks.Add(@{prefix=$key;level=$level;text=$message})
}
$state.DesktopRoleNotice={
    param($key,$view,$ms)
    $script:launcherChecks.Add(@{prefix=$key;level='DEBUG';text=('Owned process check: '+$view.Details)})
    $script:launcherChecks.Add(@{prefix=$key;level='CONTEXT';text=$view.Reason})
    try{Save-DesktopOwnerReceipt $key $view.Members}
    catch{$script:launcherChecks.Add(@{prefix=$key;level='ERROR';text='Could not save owned process identities. Verify the game and launcher before reopening ECC.'})}
    $script:launcherChecks.Add(@{prefix=$key;level='PERF';text=('Owned process check took {0:N2} ms.' -f $ms)})
}
Initialize-ServerManager $state
Import-Module (Join-Path $modules HytaleDeviceAuth.psm1) -DisableNameChecking
Initialize-EccHytaleDeviceAuth $state
if(!$state.GameLogSources){$state.GameLogSources=@{}}
. (Join-Path $PSScriptRoot ServerMessages.ps1)
$state.DesktopAuthSend={
    param($prefix,$command)
    if(!(Get-ServerStatus -Prefix $prefix).Running){throw 'Hytale stopped.'}
    Send-DesktopServerMessage $prefix @{mode='command';text=$command}
}
. (Join-Path $PSScriptRoot CommandBridge.ps1)
. (Join-Path $PSScriptRoot ScheduleStore.ps1)
. (Join-Path $PSScriptRoot DiscordTemplates.ps1)
. (Join-Path $PSScriptRoot Automation.ps1)
function Write-DesktopScheduleProgress($item){
    $event=@{id=$item.id;prefix=$item.prefix;kind=$item.kind}
    [Console]::WriteLine('PROGRESS-'+$replyPrefix+(ConvertTo-Json -InputObject $event -Compress))
}
function Get-MaintenanceBackupFolder($profile){
    if($profile.KnownGame -ne 'Hytale' -or [string]::IsNullOrWhiteSpace($profile.BackupDir) -or
       $profile.BackupDir -match '(^|[\\/])\.\.([\\/]|$)'){Refuse 'Backup checks require a configured local Hytale backup directory.'}
    $path=LocalPath ([IO.Path]::Combine($profile.FolderPath,$profile.BackupDir))
    if(![IO.Directory]::Exists($path)){Refuse 'The configured backup folder is missing.'}
    return $path
}
function Confirm-MaintenanceBackup($profile,[datetime]$since,[datetime]$until=[datetime]::UtcNow){
    $folder=Get-MaintenanceBackupFolder $profile
    $latest=$null
    $count=0
    foreach($file in [IO.DirectoryInfo]::new($folder).EnumerateFiles('*.zip')){
        if(++$count -gt 4096){Refuse 'Too many backup archives to check safely.'}
        if($file.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        if($file.LastWriteTimeUtc -lt $since -or $file.LastWriteTimeUtc -gt $until){continue}
        if(!$latest -or $latest.LastWriteTimeUtc -lt $file.LastWriteTimeUtc){$latest=$file}
    }
    if(!$latest){Refuse 'No new game backup ZIP was found since shutdown began.'}
    # Keep expensive decompression off the server pipe. Only the desktop host sees this identity.
    return @{path=(LocalPath $latest.FullName);size=$latest.Length;written=$latest.LastWriteTimeUtc.ToFileTimeUtc()}
}
$script:maintenanceStops=@{}
function Assert-MaintenanceTransport($key,$profile){
    $owner=$state.PriorityLaunchJobs[$key+':Server'].Owner
    if(!$owner){Refuse 'The maintenance target has no native owner.'}
    if($profile.KnownGame -eq 'Palworld'){
        # Maintenance uses graceful shutdown via the same REST adapter as Server Control.
        # Never route Palworld through legacy console-window selection or forced termination.
        if($profile.EccDesktop.protocol -ne 'REST' -or $profile.SaveMethod -ne 'rest'){
            Refuse 'Palworld requires REST for a confirmed restart. Check the saved connection before maintenance.'
        }
        Assert-DesktopListener $owner $profile Rest 8212
        return
    }
    if($profile.KnownGame -eq 'Satisfactory'){
        # An old stdin stop can contain a named save. Never fall through to the
        # generic console transport, including when checking a group plan.
        if($profile.StopMethod -ne 'SatisfactoryApi' -or $profile.SaveMethod -notin 'SatisfactoryApi','none',''){
            Refuse 'Satisfactory maintenance requires API Shutdown and game-managed saves.'
        }
        Assert-DesktopListener $owner $profile SatisfactoryApi 7777
        return
    }
    if($profile.StopMethod -ne 'stdin' -or [string]::IsNullOrWhiteSpace($profile.StdinStopCommand) -or
       $profile.SaveMethod -notin 'stdin','none','' -or ($profile.SaveMethod -eq 'stdin' -and
       [string]::IsNullOrWhiteSpace($profile.StdinSaveCommand) -and [string]::IsNullOrWhiteSpace($profile.StdinSave))){
        Refuse 'Maintenance requires a configured graceful stop. Process termination is unsupported.'
    }
    if($profile.StdinPreferWindow -or !$owner.StandardInput -or
       ![object]::ReferenceEquals($owner.StandardInput,$state.StdinHandles[$key])){
        Refuse 'Maintenance requires the original owned console input stream.'
    }
}
$state.DesktopMaintenanceCheck={param($key,$profile) Assert-MaintenanceTransport $key $profile}
function Update-MaintenanceReadiness($request){
    # During maintenance the normal idle/restart monitor is suspended. The
    # Palworld ready signal still needs a fresh read-only roster from this launch.
    $key=$request.prefix
    $entry=$state.RunningServers[$key]
    if(!$entry -or $state.Profiles[$key].KnownGame -ne 'Palworld' -or
       !$request.gameIdentity -or $entry.DesktopGameIdentity -cne $request.gameIdentity -or
       $entry.Pid -ne $request.pid -or ([datetimeoffset]$entry.StartTime).ToUnixTimeMilliseconds() -ne $request.started -or
       $entry.DesktopRevision -cne $request.profileRevision){return}
    $now=[datetime]::UtcNow
    if($entry.MaintenanceRosterDue -gt $now -or
       (!$entry.DesktopReadyConfirmed -and ($entry.DesktopReadyReported -or $entry.DesktopReadyDeadline -le $now)) -or
       ($entry.DesktopRoster -and $entry.DesktopRoster.Observed -ge $entry.StartTime -and $entry.DesktopRoster.Until -gt $now)){return}
    $entry.MaintenanceRosterDue=$now.AddSeconds(10)
    try{
        AssertCommandOwner $key
        $null=Get-DesktopPlayers $key $request
    }catch{
        if(!$entry.MaintenanceRosterWarned){
            $entry.MaintenanceRosterWarned=$true
            $script:launcherChecks.Add(@{prefix=$key;level='WARN';text='Waiting for the Palworld REST roster after maintenance. Check server startup and REST credentials.'})
        }
    }
}
function Assert-MaintenanceStep($request){
    if($request.update -or $request.kind -eq 'Update'){
        Refuse 'Use the official game installer outside ECC, then refresh the existing server files.'
    }
    $key=$request.prefix
    if($key -cnotmatch '\A[A-Z0-9_-]{1,32}\z'){Refuse 'Invalid maintenance target.'}
    $profile=LoadProfile $key $request.profileRevision
    if($request.kind -eq 'Preflight'){
        Assert-EccLaunchJava $profile
        Assert-DesktopPzLaunch $profile
        Assert-DesktopSpecialLaunch $profile
    }
    if($request.kind -eq 'Backup'){
        $stop=$script:maintenanceStops[$key]
        if(!$stop -or $stop.revision -cne $request.profileRevision -or $stop.pid -ne $request.pid -or
           $stop.started -ne $request.started -or $state.RunningServers[$key]){Refuse 'A verified maintenance stop is required.'}
        $reply.maintenanceBackup=Confirm-MaintenanceBackup $profile $stop.since $stop.until
        return
    }
    $target=@(Snapshot | Where-Object prefix -eq $key)
    if($target.Count -ne 1 -or !$target[0].online -or $target[0].shutdown -or
       $target[0].pid -ne $request.pid -or $target[0].started -ne $request.started -or
       $target[0].gameIdentity -cne $request.gameIdentity -or
       $target[0].profileRevision -cne $request.profileRevision){Refuse 'The maintenance process or profile changed. Check ownership before rescheduling.'}
    # A launcher alone can be online while ECC is still looking for the actual game.
    if(!$target[0].gamePids.Count){Refuse 'Game process not verified. Check the launcher before sending another command.'}
    Assert-MaintenanceTransport $key $profile
    if($state.Profiles -and $state.Profiles[$key].KnownGame -eq 'Satisfactory' -and
       $state.Profiles[$key].StopMethod -ne 'SatisfactoryApi'){
        Refuse 'The running Satisfactory profile requires API Shutdown. Check its launch settings before maintenance.'
    }
    if($profile.EditionId -in 'bed','terraria','rust','ase','asa' -or $profile.Executable -match '(^|[\\/])bedrock_server\.exe$' -or
       $profile.KnownGame -notin 'Hytale','Minecraft','ProjectZomboid','Valheim','SPT','7DaysToDie','Satisfactory','Palworld'){
        Refuse 'No supported startup readiness check for this game.'
    }
    if($request.players -and ($profile.EccDesktop.protocol -eq 'Disabled' -or
       ($profile.KnownGame -notin 'Minecraft','Hytale','ProjectZomboid','7DaysToDie','Palworld' -and
        $profile.ChatCommand -notmatch '^[/.a-z0-9_-]+ +"\{message\}"$|^[/.a-z0-9_-]+ +\{message\}$'))){
        Refuse 'Enable a supported player notice command or turn off player notices before scheduling.'
    }
    if($request.backup){[void](Get-MaintenanceBackupFolder $profile)}
    AssertCommandOwner $key
    if($request.kind -eq 'Preflight'){
        # A save policy of "none" can still allow graceful shutdown. Do not
        # present game-managed saves as an ECC save command or a verified save.
        $reply.noSaveCommand=$profile.KnownGame -in 'Satisfactory','Hytale' -or [string]::IsNullOrWhiteSpace($profile.SaveMethod) -or $profile.SaveMethod -eq 'none'
    }
}
function Assert-DesktopQueuedGame($identity,$enqueued){
    # The launcher can predate the request while its game does not.
    foreach($member in ([string]$identity).Split(',')){
        if($member -cnotmatch '\A[1-9][0-9]*:([1-9][0-9]*)\z' -or
           [datetimeoffset]::new([long]$Matches[1],[timespan]::Zero).ToUnixTimeMilliseconds() -ge $enqueued){
            Refuse 'The game changed after this request was queued. Refresh the running server.'
        }
    }
}
function Invoke-ScheduledServerAction($item,$decision=$null,[switch]$ReviewOnly,$DiscordIdentity=$null){
    $key=[string]$item.prefix
    if($key -notmatch '^[A-Z0-9_-]{1,32}$' -or $item.kind -notin 'Start','Stop','Restart'){Refuse 'Invalid scheduled operation.'}
    $target=@(Snapshot | Where-Object prefix -eq $key)
    $command=@{action=$item.kind;prefix=$key;profileRevision=$item.profileRevision}
    if($item.kind -ne 'Start'){
        if($target.Count -ne 1 -or !$target[0].online -or $target[0].unknown -or $target[0].launcherPending -or $target[0].shutdown){
            Refuse 'No confirmed running game available for this scheduled action.'
        }
        if($item.enqueued -and $target[0].started -ge $item.enqueued){Refuse 'A newer process replaced the scheduled operation target.'}
        if($item.enqueued -and $item.action -in 'Tick','Discord'){Assert-DesktopQueuedGame $target[0].gameIdentity $item.enqueued}
        if($state.RunningServers[$key].DesktopRevision -cne $item.profileRevision){Refuse 'The running process uses a different profile revision.'}
        # Only timers and authenticated Discord requests use their own time cutoffs.
        # A manual review must match the exact process shown when it opened.
        if(!$decision -and $item.action -notin 'Tick','Discord'){
            if(($item.pid -isnot [int] -and $item.pid -isnot [long]) -or $item.pid -le 0 -or
               ($item.started -isnot [int] -and $item.started -isnot [long]) -or $item.started -le 0 -or
               !$target[0].online -or $target[0].pid -ne $item.pid -or $target[0].started -ne $item.started -or
               ($target[0].gameIdentity -and $target[0].gameIdentity -cne $item.gameIdentity)){
                Refuse 'Run now refused because the reviewed server changed or its identity is missing. Close this dialog and review the running server again.'
            }
        }
        if($decision){
            if(!$target[0].online -or $decision.pid -ne $target[0].pid -or $decision.started -ne $target[0].started -or
               $decision.gameIdentity -cne $target[0].gameIdentity){
                Refuse 'The running game changed during the automatic check. No stop or restart was sent. Refresh Server Control.'
            }
            $command.emptyObserved=$decision.observed
            if($decision.requireEmpty){$command.requireEmpty=$true}
        }
        if($decision -or $item.action -eq 'Tick'){
            $command.requireRoster=$true
            if(!$decision -and $state.Profiles[$key].EccDesktop.drain){$command.requireEmpty=$true}
            $live=$state.RunningServers[$key]
            if($state.Profiles[$key].KnownGame -eq 'ProjectZomboid'){
                if($item.kind -eq 'Restart' -and $decision.pzWarnings -and (Test-DesktopRoutineWarnings $key $live)){
                    $command.pzWarnings=$true
                }else{$command.requireEmpty=$true}
            }
            if(!$decision -and !(Test-DesktopFreshRoster $live ([datetime]::UtcNow))){
                $null=Get-DesktopPlayers $key $target[0]
            }
            if(!$decision -and $live.DesktopRoster){$command.emptyObserved=([datetimeoffset]$live.DesktopRoster.Observed).ToUnixTimeMilliseconds()}
            Assert-DesktopAutomaticRoster $key $live $command
        }
        if($state.Profiles -and $state.Profiles[$key].KnownGame -eq 'Satisfactory' -and
           $state.Profiles[$key].StopMethod -ne 'SatisfactoryApi'){
            Refuse 'Satisfactory requires API Shutdown. Review the running profile before scheduling a stop or restart.'
        }
        $command.pid=$target[0].pid
        $command.started=$target[0].started
        $command.gameIdentity=$target[0].gameIdentity
    }
    if($ReviewOnly){return}
    if($item.action -eq 'Discord' -and $item.acknowledge -eq $true){
        Write-DiscordAcknowledgement $item $DiscordIdentity
    }
    if($item.action -eq 'Run'){$item.dispatchAttempted=$true}
    Invoke-GuardedServerAction $command
}
function Invoke-GuardedServerAction($request){
    $guard=$null
    $lifecycle=$request.action -cin 'Start','Stop','Restart'
    if($lifecycle){
        $discordAction.kind=$request.action
        $discordAction.prefix=([string]$request.prefix).ToUpperInvariant()
        $discordAction.revision=$request.profileRevision
        if($request.action -eq 'Stop' -and $state.RunningServers[$discordAction.prefix]){
            $discordAction.revision=$state.RunningServers[$discordAction.prefix].DesktopRevision
        }
        $discordAction.reviewed=$true
    }
    try{
        if($request.action -in 'Start','Restart' -and $request.prefix -match '^[a-z0-9_-]{1,32}$'){
            Assert-EccPortableStorage $Root
            $lock=LocalPath ([IO.Path]::Combine($Root,'Profiles',('.ecc-game-tool-'+$request.prefix.ToUpperInvariant()+'.lock')))
            try{$guard=[IO.File]::Open($lock,'OpenOrCreate','ReadWrite','None')}catch{Refuse 'Game files are busy or not writable. Wait for updates before starting.'}
        }
        Execute $request | Out-Null
        if($lifecycle -and !$reply.deferred){$discordAction.confirmed=$true}
    }finally{if($guard){$guard.Dispose()}}
}
. (Join-Path $PSScriptRoot PerformanceBridge.ps1)
# Only the native host negotiates cooperative waits on the private pipe.
# Keep one runspace and one owner for each native handle. Never replay a stop.
if($replyPipe -and $env:ECC_SHUTDOWN_PUMP -eq '1'){
    $env:ECC_SHUTDOWN_PUMP=$null
    $script:stopTickets=@{}
    $state.DesktopShutdownPump={
        param($target,$phase,$seconds,$elapsed,$wrapper)
        if($script:detachSignal -and $script:detachSignal.WaitOne(0)){throw 'Operator exited without stopping servers.'}
        $row=$script:stopRows[$target]
        if(!$row){throw 'Missing shutdown owner.'}
        $message=if($phase -eq 'saving'){'Waiting before sending the stop command.'}
            elseif($wrapper -eq 'launcher'){'Minecraft exited. Checking the waiting launcher.'}
            elseif($wrapper -eq 'refused'){'Launcher identity or final save unconfirmed. Waiting for natural exit.'}
            else{'Stop sent. Waiting for the game, backups and launcher to exit.'}
        $row.shutdown=@{phase=$phase;seconds=[int]$seconds;elapsed=[int][Math]::Floor($elapsed);message=$message}
        $ticket=[guid]::NewGuid().ToString('N')
        $script:stopTickets[$ticket]=$true
        $checks=$script:launcherChecks
        try{
            [Console]::WriteLine('WAIT-'+$script:replyPrefix+$ticket)
            while($null -ne ($incoming=[Console]::ReadLine())){
                if($incoming -ceq "CONTINUE-$ticket"){return}
                # A nested stop can finish first. Yield the suspended caller again.
                if($incoming -cmatch '^CONTINUE-([a-f0-9]{32})$' -and $script:stopTickets[$Matches[1]]){
                    [Console]::WriteLine('WAIT-'+$script:replyPrefix+$Matches[1])
                    continue
                }
                Invoke-DesktopWorkerRequest $incoming
            }
            throw 'Desktop host disconnected during shutdown.'
        }finally{
            $script:stopTickets.Remove($ticket)
            $script:launcherChecks=$checks
        }
    }
}
function Invoke-DesktopWorkerRequest([string]$line){
    if($script:detachSignal -and $script:detachSignal.WaitOne(0)){return}
    $request=$null
    $resume=$null
    $discordAction=@{}
    $script:launcherChecks=[Collections.Generic.List[object]]::new()
    $reply=@{ok=$true;servers=@()}
    $timer=[Diagnostics.Stopwatch]::StartNew()
    try{
        $request=ConvertFrom-Json -InputObject $line
        if($request.action -eq 'Status' -and $request.syncId -cmatch '\A[a-f0-9]{32}\z'){$reply.syncId=$request.syncId}
        if($request.action -eq 'Resume'){
            $resume=$null
            foreach($pending in $script:deferredRestarts.Values){
                if($pending.Ticket.token -ceq $request.token){$resume=$pending;break}
            }
            if(!$resume -or [Diagnostics.Stopwatch]::GetTimestamp() -lt $resume.Ready){$resume=$null;Refuse 'Restart ticket is stale or not yet due.'}
            $key=$resume.Ticket.prefix
            $script:deferredRestarts.Remove($key)
            $request=$resume.Original
            $discordAction=$resume.Discord
            try{Invoke-GuardedServerAction @{action='Start';prefix=$key;profileRevision=$resume.Revision}}
            finally{$discordAction.kind='Restart'}
        }
        elseif($request.action -eq 'Discord'){
            if($request.kind -cnotin 'Start','Stop','Restart','Status','Players','Save','Info','Version' -or
               $request.prefix -cnotmatch '\A[A-Z0-9_-]{1,32}\z'){Refuse 'Unsupported Discord action.'}
            $discordAction=@{remote=$true;prefix=$request.prefix;kind=$request.kind}
            $identity=Assert-DesktopScheduleProfile $request -PublicIdentity
            # The listener may have waited for earlier actions or for this worker.
            # Never refresh the original message time on admission.
            $now=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
            if($request.messageId -isnot [string] -or $request.messageId -cnotmatch '\A[0-9]{1,20}\z' -or
               $request.enqueued -isnot [long] -or $request.enqueued -lt ($now-60000) -or $request.enqueued -gt ($now+5000)){
                Refuse 'The Discord message is missing its identity or outside the allowed time window. Check the server before trying again.'
            }
            $owned=$state.RunningServers[$request.prefix]
            if($owned -and (!$owned.StartTime -or ([DateTimeOffset]$owned.StartTime).ToUnixTimeMilliseconds() -ge $request.enqueued)){
                Refuse 'The server started after this Discord message. Check Server Control before sending a new command.'
            }
            $discordAction.reviewed=$true
            if($request.kind -in 'Status','Players','Save','Info','Version'){
                if($owned -and $owned.DesktopRevision -cne $request.profileRevision){Refuse 'Running profile changed.'}
                if($request.kind -in 'Save','Info','Version'){
                    $managed=@(Snapshot | Where-Object prefix -eq $request.prefix)
                    if(!$owned -or $managed.Count -ne 1 -or !$managed[0].online -or $managed[0].unknown -or !$managed[0].gamePids.Count -or
                       $managed[0].shutdown -or $script:stopRows[$request.prefix] -or
                       ![object]::ReferenceEquals($owned,$state.RunningServers[$request.prefix])){
                        Refuse 'This command requires a verified running game. Check Server Control for a launcher, changed process or shutdown in progress.'
                    }
                    $queuedIdentity=$managed[0].gameIdentity
                    Assert-DesktopQueuedGame $queuedIdentity $request.enqueued
                }
                if($request.acknowledge -eq $true){Write-DiscordAcknowledgement $request $identity}
                if($request.kind -in 'Info','Version'){
                    $discordAction.detail=Invoke-DesktopDiscordQuery $request.prefix $request.kind
                }elseif($request.kind -eq 'Save'){
                    AssertCommandOwner $request.prefix
                    $saved=Invoke-ProfileCommand -Prefix $request.prefix -CommandName 'save' -SharedState $state -DiscordReply
                    if(!$saved.Success){Refuse 'The profile did not confirm a save request.'}
                }
                if($request.kind -in 'Save','Info','Version'){
                    $latest=@(Snapshot | Where-Object prefix -eq $request.prefix)
                    if($latest.Count -ne 1 -or !$latest[0].online -or $latest[0].unknown -or $latest[0].shutdown -or
                       $latest[0].gameIdentity -cne $queuedIdentity -or
                       ![object]::ReferenceEquals($owned,$state.RunningServers[$request.prefix])){
                        $discordAction.detail=$null
                        Refuse 'Server changed during the command. Check delivery before repeating it.'
                    }
                }
                $discordAction.confirmed=$true
            }else{Invoke-ScheduledServerAction $request -DiscordIdentity $identity}
        }
        elseif($request.action -eq 'Maintenance'){Assert-MaintenanceStep $request}
        elseif($request.maintenance -and $request.action -eq 'Status' -and $request.kind -in 'Joinable','Complete'){
            Update-MaintenanceReadiness $request
        }
        elseif($request.action -eq 'Monitor'){Invoke-DesktopAutomation $request.settings}
        elseif($request.action -eq 'Operations'){$reply.result=Invoke-DesktopSchedule $request}
        elseif($request.maintenance -and $request.action -eq 'Send'){
            Assert-MaintenanceStep $request
            Invoke-GuardedServerAction $request
        }
        elseif($request.maintenance -and $request.action -eq 'Stop'){
            Assert-MaintenanceStep $request
            # Scheduled plans omit requireEmpty. An explicitly approved agent
            # stop supplies false, while a last-player request supplies true.
            $pzMaintenance=$state.Profiles[$request.prefix].KnownGame -eq 'ProjectZomboid'
            if(!$request.requireEmpty -and ($pzMaintenance -or $request.requireEmpty -isnot [bool])){
                $launch=$state.RunningServers[$request.prefix]
                if(!(Test-DesktopFreshRoster $launch ([datetime]::UtcNow))){
                    $null=Get-DesktopPlayers $request.prefix $request
                }
                if(!(Test-DesktopFreshRoster $launch ([datetime]::UtcNow))){
                    Refuse 'Maintenance paused. Wait for a verified player count before stopping this server.'
                }
                $request | Add-Member -Force -NotePropertyMembers @{
                    requireRoster=$true
                    requireEmpty=$pzMaintenance -or [bool]$state.Profiles[$request.prefix].EccDesktop.drain
                    emptyObserved=([datetimeoffset]$launch.DesktopRoster.Observed).ToUnixTimeMilliseconds()
                }
                if(!$request.requireEmpty){Assert-DesktopAutomaticRoster $request.prefix $launch $request}
            }
            if($request.requireEmpty){
                if($request.requiredGame -and $request.requiredGame -cne $state.Profiles[$request.prefix].KnownGame){
                    Refuse 'The game changed before the last-player shutdown.'
                }
                Assert-EmptyRoster $state.RunningServers[$request.prefix] $request.emptyObserved
            }
            $since=[datetime]::UtcNow
            Invoke-GuardedServerAction $request
            $script:maintenanceStops[$request.prefix]=@{since=$since;until=[datetime]::UtcNow;revision=$request.profileRevision
                pid=$request.pid;started=$request.started}
        }
        else{Invoke-GuardedServerAction $request}
    }catch{
        $reply.ok=$false
        $reply.error=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{'ECC could not complete the server operation. Check the saved profile, process status and local permissions.'}
    }
    try{$reply.servers=@(Snapshot)}catch{
        [void]$reply.Remove('servers')
        $reply.ok=$false
        $reply.error='Server ownership could not be verified. Retry status.'
    }
    if($reply.deferred){
        $script:deferredRestarts[$reply.deferred.prefix].Original=$request
    }elseif($resume -and $resume.Event){
        try{
            $reply.result=Invoke-DesktopSchedule @{op='FinishRestart';event=$resume.Event;original=$request.op;success=[bool]$discordAction.confirmed} -FinishRestart
        }catch{$reply.ok=$false;$reply.error='Restart finished but history could not be confirmed. Check server status.'}
    }
    if(!$reply.deferred -and $request.action -eq 'Monitor' -and $discordAction.kind){
        try{Add-DesktopManualHistory @{prefix=$discordAction.prefix;action=$discordAction.kind;automatic=$true} ([bool]$discordAction.confirmed)}
        catch{$reply.historyWarning='Automatic action history could not be saved.'}
    }
    if(!$reply.deferred -and $discordAction.kind){Complete-DesktopDiscordResponse $discordAction $reply}
    if(!$reply.deferred -and $request.action -eq 'Discord'){$request.action=$request.kind}
    if(!$reply.deferred -and $request.action -in 'Start','Stop','Restart'){
        try{Add-DesktopManualHistory $request $reply.ok}
        catch{$reply.historyWarning='Server Control returned a result but ECC could not record it in Operations History. Check Config folder access.'}
    }
    if($reply.ContainsKey('servers')){
        try{
            Update-DesktopPerformance $state $reply.servers
            if($script:treeFeed){
                $latestTree=$script:treeFeed.Mail.Result
                if($script:treeFeed.Mail.Error){
                    $reply.treeSample=@{failed=$true}
                }elseif($latestTree -and ![object]::ReferenceEquals($latestTree,$script:lastTreeSample)){
                    $script:lastTreeSample=$latestTree
                    $reply.treeSample=@{elapsed=$latestTree.elapsed;failed=$latestTree.failed;roots=$latestTree.Roots.Count}
                }
            }
        }
        catch{$script:launcherChecks.Add(@{prefix='';level='WARN';text='Process metrics unavailable.'})}
    }
    $operationMs=[math]::Round($timer.Elapsed.TotalMilliseconds,3)
    $timer.Restart()
    # The host consumes an intermediate restart ticket internally. Leave other
    # servers' unread output for the next status or completion packet.
    try{if($reply.deferred){$reply.logs=@()}else{$reply.logs=@(Read-DesktopLogs)}}
    catch{$reply.logs=@(@{prefix='';level='WARN';text='ECC could not read local server logs. Retry on the next status refresh.'})}
    # Reuse this poll's reader state. A quiet log is still a valid source.
    if($reply.servers){
        $feeds=@{}
        foreach($tail in $tails){
            if(!$tail.Closed -and $tail.FeedAvailable){$feeds[$tail.Key]=$true}
        }
        foreach($server in $reply.servers){$server.logAvailable=[bool]$feeds[$server.prefix]}
    }
    if(!$reply.deferred){
        try{Update-DesktopDiscordReadiness $reply}
        catch{$reply.discordWarning='Could not evaluate Discord startup readiness. Check server status in ECC.'}
    }
    $reply.recoveries=@(Get-DesktopPendingRestarts)
    if($script:launcherChecks.Count){$reply.notices=$script:launcherChecks.ToArray();$reply.logs+=$script:launcherChecks.ToArray()}
    if($reply.historyWarning){$reply.logs+=@(@{prefix='';level='WARN';text=$reply.historyWarning})}
    if($reply.discordWarning){$reply.logs+=@(@{prefix='';level='WARN';text=$reply.discordWarning})}
    $reply.work=$script:eccWork
    $reply.timings=@{operationMs=$operationMs;logMs=[math]::Round($timer.Elapsed.TotalMilliseconds,3)}
    [Console]::WriteLine($replyPrefix+(ConvertTo-Json -InputObject $reply -Depth 5 -Compress))
    $script:eccWork.Clear()
}
try{
    while($null -ne ($line=[Console]::ReadLine())){
        if($script:detachSignal -and $script:detachSignal.WaitOne(0)){break}
        Invoke-DesktopWorkerRequest $line
    }
}finally{
    $detached=$script:detachSignal -and $script:detachSignal.WaitOne(0)
    try {
        if($detached){
            try{Save-DesktopDetachedOwners}
            catch{[Console]::Error.WriteLine('Unable to checkpoint detached processes. Check game consoles before resuming recovery.')}
        }
        if($replyPipe){try{$replyWriter.Dispose()}catch [IO.IOException]{}}
        Stop-DesktopPerformance
        foreach($tail in $tails){foreach($source in $tail.Readers.Values){Stop-DesktopLogBatch $source}}
        if($script:logPool){$script:logPool.Dispose()}
    }finally{
        if($script:detachSignal){$script:detachSignal.Dispose()}
        # No commands or timers after detachment. Preserve stdin and output
        # drains so closing the UI cannot send EOF to a running server.
        if($detached){
            $lastMembership=$null
            while($state.PriorityLaunchJobs.Count){
                $alive=$false
                $membership=foreach($binding in @($state.PriorityLaunchJobs.Keys)){
                    $job=$state.PriorityLaunchJobs[$binding]
                    try{
                        foreach($member in $job.Owner.Snapshot()){
                            $alive=$true
                            "$binding-$($member.Pid)-$($member.StartedUtc)"
                        }
                    }catch{if(!$job.Owner.IsDisposed){$alive=$true}}
                }
                if(!$alive){break}
                $stamp=$membership -join '|'
                if($stamp -ne $lastMembership){
                    try{Save-DesktopDetachedOwners;$lastMembership=$stamp}catch{$lastMembership=$null}
                }
                Start-Sleep -Seconds 3
            }
            if($state.DesktopLaunchCopies){
                foreach($key in @($state.DesktopLaunchCopies.Keys)){
                    & $manager {param($k,$s) Remove-EccDesktopLaunchCopies $k $s -Detached} $key $state
                }
            }
        }
    }
}
