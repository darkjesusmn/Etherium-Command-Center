$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# =============================================================================
# ServerManager.psm1  -  Start / stop / monitor game server processes
# Compatible with PowerShell 5.1+
# =============================================================================



if (-not ('Ecc.Diagnostics' -as [type])) { Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1') }
Import-Module (Join-Path $PSScriptRoot 'ProfileManager.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'ProcessPriority.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'PriorityLaunchJob.psm1') -ErrorAction Stop
if(-not ('Ecc.ManagedOutputCapture' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'ManagedOutputCapture.cs') -ErrorAction Stop}
Import-Module (Join-Path $PSScriptRoot 'HytaleDeviceAuth.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'PzLifecycleRequests.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'DiagnosticPolicy.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'HttpResources.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'ApiOutcome.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'NativeOutcome.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'ReadinessEvidence.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'TcpCommandOutcome.psm1') -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'ServerDiscovery.psm1') -ErrorAction Stop

$script:State       = $null
$script:DiscordVoiceHistory = [hashtable]::Synchronized(@{})
$script:ModuleRoot  = $PSScriptRoot
$script:ErrorThrottle = [hashtable]::Synchronized(@{})
function _EnterServerDiscovery([string]$Role) {
    if($script:DiscoveryScope){return @{Scope=$script:DiscoveryScope;Owned=$false}}
    $scope=New-EccServerDiscovery $Role;$script:DiscoveryScope=$scope
    @{Scope=$scope;Owned=$true}
}
function _ExitServerDiscovery($Lease,$State,$Result,[string]$Prefix='') {
    try{if($Lease.Owned){$script:DiscoveryScope=$null;Complete-EccServerDiscovery $Lease.Scope $State $Result $Prefix}}catch{}
}
function _DiscoveryCount([string]$Counter,[long]$Count=1,[switch]$Uncertain) {Add-EccServerDiscovery $script:DiscoveryScope $Counter $Count -Uncertain:$Uncertain}
function _SetDiscoveryRuntimeUnconfirmed([string]$Prefix,$SharedState,[switch]$Recovered) {
    try{
        $detail='Process discovery is unconfirmed; running/stopped status is unknown.'
        $prior=if($SharedState.ServerRuntimeState){$SharedState.ServerRuntimeState[$Prefix]}else{$null}
        if($Recovered){if($prior.Code -eq 'blocked' -and $prior.Detail -eq $detail){Set-ServerRuntimeState -Prefix $Prefix -State online -Detail 'A compatible process was observed again; gameplay readiness is not verified.' -SharedState $SharedState}}
        elseif($prior.Code -notin @('failed','startup_failed','blocked')){Set-ServerRuntimeState -Prefix $Prefix -State blocked -Detail $detail -SharedState $SharedState}
    }catch{}
}
function _GetDiscoveryUnavailableMessage($Status,$Profile) {
    if($Status.RunningKnown -eq $false){return '[UNCONFIRMED] Process discovery is unavailable or ambiguous; command/probe refused. Running/stopped status is unknown.'}
    if($Status.DiscoveryEvidence.decision -eq 'not_observed'){return '[UNAVAILABLE] No compatible process was observed by the completed lookup; process-tree exit was not independently verified.'}
    return "[OFFLINE] $($Profile.GameName) is not running."
}
function _CompleteFailedPriorityLaunch($SharedState,[string]$Prefix,[string]$Source,$Owner,$Process,$Failure) {
    if($Owner -and $Owner.IsResumed){return $null}
    $launchStdin=if($Owner){$Owner.StandardInput}else{$null}
    $nativeFailure=Get-EccPriorityLaunchFailure $Failure
    if($nativeFailure){
        if($Owner -and $nativeFailure.Owner -and -not [object]::ReferenceEquals($Owner,$nativeFailure.Owner)){throw 'Foreign failed-launch ownership refused; original owner retained.'}
        $Owner=$nativeFailure.Owner;$receipt=$nativeFailure.Receipt
    }
    elseif($Owner -and -not $Owner.IsResumed){$receipt=$Owner.RollbackFailedLaunch()}
    else{return $null}
    Register-EccFailedPriorityLaunch $SharedState $Prefix $Source $Owner $receipt $Process $launchStdin
    if(-not $receipt.OwnerRetained -and $Source -eq 'Server'){
        _StopCapturedOutput -Prefix $Prefix
    }
    return $receipt
}
function _StopFailedPriorityServer([string]$Prefix,[string]$ExpectedOwnerId='') {
    $gate=_GetServerLifecycleGate $Prefix;[Threading.Monitor]::Enter($gate)
    try{
        $binding=if($script:State.FailedPriorityLaunches){$script:State.FailedPriorityLaunches[$Prefix+':Server']}else{$null}
        if(-not $binding -or ($ExpectedOwnerId -and $binding.Owner.Generation -cne $ExpectedOwnerId)){throw 'Failed launch ownership changed; this delayed stop was refused.'}
        Resolve-EccFailedPriorityLaunch $script:State $Prefix Server
        _StopCapturedOutput -Prefix $Prefix
        _ClearServerSessionCaches -Prefix $Prefix -SharedState $script:State
        Set-ServerRuntimeState -Prefix $Prefix -State stopped -Detail 'Failed suspended launch rollback completed; owned exit was observed when a process was created, and release calls returned.'
        return $true
    }finally{[Threading.Monitor]::Exit($gate)}
}

function Initialize-ServerManager {
    param([hashtable]$SharedState)
    $script:State = $SharedState
    if(-not $SharedState.PzLifecycleCoordinator){Initialize-EccPzRequestService $SharedState}
    if (-not $script:State.ContainsKey('RunningServers'))  { $script:State['RunningServers']  = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('FailedPriorityLaunches')) { $script:State['FailedPriorityLaunches'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PriorityLaunchJobs')) { $script:State['PriorityLaunchJobs'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PzHeapLaunchers')) { $script:State['PzHeapLaunchers'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('RestartCounters')) { $script:State['RestartCounters'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PendingAutoRestarts')) { $script:State['PendingAutoRestarts'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PendingScheduledRestarts')) { $script:State['PendingScheduledRestarts'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('RestFailCounts'))  { $script:State['RestFailCounts']  = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('StdinHandles'))    { $script:State['StdinHandles']    = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('ShutdownFlags'))   { $script:State['ShutdownFlags']   = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('StopRequestedAt')) { $script:State['StopRequestedAt'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('LastAutoSave'))    { $script:State['LastAutoSave']    = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('SentWarnings'))    { $script:State['SentWarnings']    = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('ServerRuntimeState')) { $script:State['ServerRuntimeState'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PlayerActivityState')) { $script:State['PlayerActivityState'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PzIdleAttempts')) { $script:State['PzIdleAttempts'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('LatestPlayers'))   { $script:State['LatestPlayers']   = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('LatestPlayerCounts')) { $script:State['LatestPlayerCounts'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('LatestPlayerObservedAt')) { $script:State['LatestPlayerObservedAt'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PlayerQueryState')) { $script:State['PlayerQueryState'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PlayerObservationHealth')) { $script:State.PlayerObservationHealth=[hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PlayerObservationTrace')) { $script:State['PlayerObservationTrace'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('PlayerObservationPublication')) { $script:State['PlayerObservationPublication'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('DiscordCommandContext')) { $script:State['DiscordCommandContext'] = [hashtable]::Synchronized(@{}) }
    if (-not $script:State.ContainsKey('FikaHeadlessManagers')) { $script:State['FikaHeadlessManagers'] = [hashtable]::Synchronized(@{}) }
}

function _NormalizeGameIdentity {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return '' }
    return (($Name -replace '[^A-Za-z0-9]', '').ToLowerInvariant())
}

function _GetProfileKnownGame {
    param([hashtable]$Profile)

    if ($null -eq $Profile) { return '' }
    if (($Profile.Keys -contains 'KnownGame') -and -not [string]::IsNullOrWhiteSpace("$($Profile.KnownGame)")) {
        return "$($Profile.KnownGame)"
    }

    $prefix = if (($Profile.Keys -contains 'Prefix') -and $Profile.Prefix) { "$($Profile.Prefix)".ToUpperInvariant() } else { '' }
    switch ($prefix) {
        'PZ'  { return 'ProjectZomboid' }
        'HY'  { return 'Hytale' }
        'MC'  { return 'Minecraft' }
        'PW'  { return 'Palworld' }
        'DZ'  { return '7DaysToDie' }
        'VH'  { return 'Valheim' }
        'TR'  { return 'Terraria' }
        'RS'  { return 'Rust' }
        'ARK' { return 'Ark' }
        'SF'  { return 'Satisfactory' }
    }

    if (($Profile.Keys -contains 'GameName') -and $Profile.GameName) {
        return "$($Profile.GameName)"
    }

    return ''
}

function _TestProfileGame {
    param(
        [hashtable]$Profile,
        [string]$KnownGame
    )

    return ((_NormalizeGameIdentity (_GetProfileKnownGame -Profile $Profile)) -eq (_NormalizeGameIdentity $KnownGame))
}

function _CollectProfileStringValues {
    param(
        [object]$Value,
        [System.Collections.Generic.List[string]]$List,
        [System.Collections.Generic.HashSet[string]]$Seen
    )

    if ($null -eq $Value) { return }

    if ($Value -is [string]) {
        $candidate = $Value.Trim()
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and $Seen.Add($candidate)) {
            $List.Add($candidate) | Out-Null
        }
        return
    }

    if ($Value -is [System.Collections.IDictionary]) {
        foreach ($key in @('value','Value','values','Values','items','Items')) {
            if ($Value.Contains($key)) {
                _CollectProfileStringValues -Value $Value[$key] -List $List -Seen $Seen
                return
            }
        }
        return
    }

    if ($Value -is [psobject]) {
        foreach ($propName in @('value','Value','values','Values','items','Items')) {
            $prop = $Value.PSObject.Properties[$propName]
            if ($prop) {
                _CollectProfileStringValues -Value $prop.Value -List $List -Seen $Seen
                return
            }
        }
    }

    if ($Value -is [System.Collections.IEnumerable]) {
        foreach ($item in $Value) {
            _CollectProfileStringValues -Value $item -List $List -Seen $Seen
        }
    }
}

function _GetProfileExeHints {
    param([hashtable]$Profile)

    $list = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    if ($Profile -and ($Profile.Keys -contains 'ExeHints')) {
        _CollectProfileStringValues -Value $Profile.ExeHints -List $list -Seen $seen
    }

    if ($Profile -and ($Profile.Keys -contains 'Executable')) {
        $exeName = [System.IO.Path]::GetFileName((_CoalesceStr $Profile.Executable ''))
        if (-not [string]::IsNullOrWhiteSpace($exeName) -and $seen.Add($exeName)) {
            $list.Add($exeName) | Out-Null
        }
    }

    # Modern Forge/NeoForge starts through a version-specific argument file.
    # Bare shared files such as @user_jvm_args.txt do not identify a server.
    if ($Profile -and $Profile.LaunchArgs) {
        foreach ($match in [regex]::Matches([string]$Profile.LaunchArgs, '(?:^|\s)@(?:"([^"]+)"|([^\s"]+))')) {
            $argFile = if ($match.Groups[1].Success) { $match.Groups[1].Value } else { $match.Groups[2].Value }
            if ($argFile -match '[\\/]' -and $seen.Add($argFile)) { $list.Add($argFile) | Out-Null }
        }
    }

    return ,([string[]]$list.ToArray())
}

function _TestTextMatchesExecutableHint {
    param(
        [string]$Text,
        [string]$Hint
    )

    if ([string]::IsNullOrWhiteSpace($Text) -or [string]::IsNullOrWhiteSpace($Hint)) { return $false }

    # Match a complete filename, path or Java class, not a substring of another
    # server's identity (server.jar must never match HytaleServer.jar).
    $pattern = [regex]::Escape($Hint.Trim().Replace('\','/')).Replace('\*','[^/\s";]*').Replace('\?','[^/\s";]')
    return [regex]::IsMatch($Text.Replace('\','/'), '(?<![A-Za-z0-9_.$-])' + $pattern + '(?![A-Za-z0-9_.$-])', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

function _GetIsolatedGame($Profile) {
    foreach($label in $Profile.KnownGame,$Profile.GameName){
        switch ($label) {
            'Project Zomboid' {return 'ProjectZomboid'}
            'ProjectZomboid' {return 'ProjectZomboid'}
            'Hytale' {return 'Hytale'}
            'Minecraft' {return 'Minecraft'}
            'Valheim' {return 'Valheim'}
        }
    }
    switch ([string]$Profile.ProcessName) {
        'ZuluPlatformx64Architecture' {return 'ProjectZomboid'}
        'valheim_server' {return 'Valheim'}
    }
    return ''
}

function _TestGameCandidate($Game,$Profile,$Process,$Path,$CommandLine) {
    # Check the actual server before awarding folder or port points. A JRE
    # installation, shared working directory or reused port is not a game.
    $folder=[Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
    if($Game -eq 'Valheim'){
        if($Process.ProcessName -eq 'valheim_server' -and (!$folder -or !$Path)){_DiscoveryCount identity_empty -Uncertain;return $false}
        return ($Process.ProcessName -eq 'valheim_server' -and $Path -match '[\\/]valheim_server\.exe$' -and
            $folder -and $Path.Replace('/','\').StartsWith($folder.Replace('/','\').TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase))
    }
    if($Process.ProcessName -notin 'java','javaw','ZuluPlatformx64Architecture'){return $false}
    if([string]::IsNullOrWhiteSpace($CommandLine)){_DiscoveryCount identity_empty -Uncertain;return $false}
    $arguments=$CommandLine -replace '^\s*(?:"[^"]+"|\S+)\s+',''
    $pz=$arguments -match '(?:^|\s)"?zombie\.network\.GameServer"?(?:\s|$)'
    $jar=if($arguments -match '(?:^|\s)-jar\s+(?:"([^"]+)"|(\S+))'){if($Matches[1]){$Matches[1]}else{$Matches[2]}}
    if($pz){return (!$jar -and $Game -eq 'ProjectZomboid')}
    if($Game -eq 'ProjectZomboid'){return $false}
    if($jar -and [IO.Path]::GetFileName($jar) -eq 'HytaleServer.jar'){return ($Game -eq 'Hytale')}
    foreach($hint in (_GetProfileExeHints $Profile)){
        if($hint -match '\.jar$' -and $jar -and [IO.Path]::GetFileName($jar) -like $hint){return $true}
        if(!$jar -and $hint -match '\.txt$' -and (_TestTextMatchesExecutableHint $arguments $hint)){return $true}
    }
    return $false
}

function _TestForeignServerPid($State,$Prefix,[int]$Number) {
    if($Number -le 0){return $true}
    foreach($manager in @($State.FikaHeadlessManagers.Values)){
        if($manager.Pid -eq $Number -or $Number -in $manager.StopProcessIdentities.Pid){return $true}
    }
    foreach($key in @($State.RunningServers.Keys)){
        if($key -eq $Prefix){continue}
        $other=$State.RunningServers[$key]
        if($other.Pid -eq $Number -or $Number -in $other.StopProcessIdentities.Pid){return $true}
    }
    if(!$State.PriorityLaunchJobs){return $false}
    foreach($key in @($State.PriorityLaunchJobs.Keys)){
        if($key -eq ($Prefix+':Server')){continue}
        $binding=$State.PriorityLaunchJobs[$key]
        if($binding.Owner -and $Number -in $binding.Owner.Snapshot().Pid){return $true}
    }
    return $false
}

function _TestTrackedServerProcess($State,$Prefix,$Entry,$Process) {
    if(!$Process -or $Process.HasExited -or $Entry.Pid -ne $Process.Id -or
       (_TestForeignServerPid $State $Prefix $Process.Id)){return $false}
    $job=if($State.PriorityLaunchJobs){$State.PriorityLaunchJobs[$Prefix+':Server']}
    if($job){
        if($job.RuntimeEntry -and ![object]::ReferenceEquals($job.RuntimeEntry,$Entry)){return $false}
        $ticks=$Process.StartTime.ToUniversalTime().Ticks
        if(!$job.Owner.VerifyMember($Process.Id,($ticks-$ticks%10L))){return $false}
    }
    $birth=if($Entry.Process){if($Entry.Process.Id -ne $Entry.Pid){return $false};$Entry.Process.StartTime}else{$Entry.StartTime}
    return ($birth -and $Process.StartTime -and $birth.ToUniversalTime().Ticks -eq $Process.StartTime.ToUniversalTime().Ticks)
}

function _TestProfileFolderEvidence {
    param([string]$Text,[string]$Folder)
    if ([string]::IsNullOrWhiteSpace($Text) -or [string]::IsNullOrWhiteSpace($Folder)) { return $false }
    # A server can borrow another installation's JVM. Its executable is
    # not evidence that the Java arguments belong to that installation.
    $Text=$Text -replace '^\s*(?:"(?:[^"]*[\\/])?(?:javaw?|ZuluPlatformx64Architecture)(?:\.exe)?"|(?:[^\s"]*[\\/])?(?:javaw?|ZuluPlatformx64Architecture)(?:\.exe)?)(?:\s+|$)',''
    $pattern = [regex]::Escape($Folder.TrimEnd('\','/'))
    return [regex]::IsMatch($Text, '(?<![A-Za-z0-9_.$\\/-])' + $pattern + '(?=$|[\\/\s";])', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

function _IsGenericHostHint {
    param([string]$Hint)

    if ([string]::IsNullOrWhiteSpace($Hint)) { return $false }

    $normalized = $Hint.Trim().ToLowerInvariant()
    return ($normalized -in @('java','java.exe','javaw','javaw.exe','ZuluPlatformx64Architecture','ZuluPlatformx64Architecture.exe','powershell','powershell.exe','pwsh','pwsh.exe','cmd','cmd.exe','conhost','conhost.exe'))
}

function _GetProfileListeningPorts {
    param([hashtable]$Profile)

    $ports = New-Object 'System.Collections.Generic.List[int]'
    $seen = New-Object 'System.Collections.Generic.HashSet[int]'

    function _AddPort {
        param([object]$Value)
        if ($null -eq $Value) { return }
        $text = "$Value".Trim()
        if ([string]::IsNullOrWhiteSpace($text)) { return }
        $port = 0
        if ([int]::TryParse($text, [ref]$port) -and $port -gt 0 -and $port -le 65535 -and $seen.Add($port)) {
            $ports.Add($port) | Out-Null
        }
    }

    foreach ($name in @('ServerPort','GamePort','Port','QueryPort')) {
        try {
            if ($Profile.ContainsKey($name)) { _AddPort $Profile[$name] }
        } catch { }
    }
    $hasConfiguredGamePort = ($ports.Count -gt 0)

    # SatisfactoryApiPort exists in some older/non-Satisfactory saved profiles
    # because the profile editor persists the full schema.  Treating that field
    # as a universal detection port can attach an unrelated profile to whichever
    # game happens to own port 7777 (notably Palworld).
    if (_TestProfileGame -Profile $Profile -KnownGame 'Satisfactory') {
        try {
            if ($Profile.ContainsKey('SatisfactoryApiPort')) { _AddPort $Profile.SatisfactoryApiPort }
        } catch { }
    }

    $rconEnabled = $false
    try {
        $rconPassword = _CoalesceStr $Profile.RconPassword ''
        $rconEnabled = (-not [string]::IsNullOrWhiteSpace($rconPassword))
    } catch { $rconEnabled = $false }
    if ($rconEnabled) {
        try {
            if ($Profile.ContainsKey('RconPort')) { _AddPort $Profile.RconPort }
        } catch { }
    }

    $telnetEnabled = $false
    try {
        $telnetHost = _CoalesceStr $Profile.TelnetHost ''
        $telnetPassword = _CoalesceStr $Profile.TelnetPassword ''
        $telnetEnabled = ((-not [string]::IsNullOrWhiteSpace($telnetHost)) -or (-not [string]::IsNullOrWhiteSpace($telnetPassword)))
    } catch { $telnetEnabled = $false }
    if ($telnetEnabled) {
        try {
            if ($Profile.ContainsKey('TelnetPort')) { _AddPort $Profile.TelnetPort }
        } catch { }
    }

    $restEnabled = $false
    try { $restEnabled = [bool]$Profile.RestEnabled } catch { $restEnabled = $false }
    if ($restEnabled) {
        try {
            if ($Profile.ContainsKey('RestPort')) { _AddPort $Profile.RestPort }
        } catch { }
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft') {
        $properties = @{}
        $folderPath = ''
        try { $folderPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.FolderPath '')) } catch { $folderPath = (_CoalesceStr $Profile.FolderPath '') }
        if (-not [string]::IsNullOrWhiteSpace($folderPath)) {
            $serverProps = Join-Path $folderPath 'server.properties'
            if (Test-Path -LiteralPath $serverProps) {
                try {
                    foreach ($line in @(Get-Content -LiteralPath $serverProps -ErrorAction Stop)) {
                        if ($line -match '^\s*(server-port|server-portv6|query\.port|rcon\.port|enable-query|enable-rcon)\s*=\s*(.*?)\s*$') {
                            $properties[$Matches[1]]=$Matches[2]
                        }
                    }
                } catch { _DiscoveryCount config_failed -Uncertain }
            }
        }
        $bedrock=$Profile.EditionId -eq 'bed' -or $Profile.Executable -match '(^|[\\/])bedrock_server\.exe$'
        if ($properties.ContainsKey('server-port')) { _AddPort $properties['server-port'] }
        elseif (-not $hasConfiguredGamePort) { if($bedrock){_AddPort 19132}else{_AddPort 25565} }
        if($bedrock){
            if($properties.ContainsKey('server-portv6')){_AddPort $properties['server-portv6']}else{_AddPort 19133}
        }else{
            if ($properties['enable-query'] -ieq 'true') { _AddPort $properties['query.port'] }
            if ($properties['enable-rcon'] -ieq 'true') { _AddPort $properties['rcon.port'] }
        }
    }
    if (-not $hasConfiguredGamePort -and (_TestProfileGame -Profile $Profile -KnownGame 'Hytale')) {
        $configuredPort = $null
        try {
            $configPath = Join-Path ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)) 'config.json'
            if (Test-Path -LiteralPath $configPath) { $configuredPort = (Get-Content -LiteralPath $configPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop).Port }
        } catch { _DiscoveryCount config_failed -Uncertain }
        if ($configuredPort) { _AddPort $configuredPort } else { _AddPort 5520 }
    }
    if (-not $hasConfiguredGamePort -and (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid')) {
        _AddPort 16261
    }

    return [int[]]$ports.ToArray()
}

function _FindListeningProcessForProfile {
    param([hashtable]$Profile)
    $lease=_EnterServerDiscovery ports;$scope=$lease.Scope
    try{
    $scope.Phase='config'
    $ports = @(_GetProfileListeningPorts -Profile $Profile)
    if (-not $ports -or $ports.Count -eq 0) {$scope.Decision='not_configured';return $null }

    $owners = New-Object 'System.Collections.Generic.HashSet[int]'
    $netstatLines = $null
    foreach ($protocol in @('TCP','UDP')) {
        $scope.Phase='native_query'
        $command = if ($protocol -eq 'TCP') { 'Get-NetTCPConnection' } else { 'Get-NetUDPEndpoint' }
        $nativeAvailable = [bool](Get-Command -Name $command -ErrorAction SilentlyContinue)
        if ($nativeAvailable) {
            _DiscoveryCount native_queries
            try {
                $arguments = @{LocalPort=[uint16[]]$ports;ErrorAction='Stop'}
                if ($protocol -eq 'TCP') { $arguments.State='Listen' }
                foreach ($endpoint in @(& $command @arguments)) {
                    if ([int]$endpoint.OwningProcess -gt 0) { [void]$owners.Add([int]$endpoint.OwningProcess) }
                }
                $scope[$protocol]='returned'
            } catch { $nativeAvailable=$false;$scope[$protocol]='failed';_DiscoveryCount native_failed }
        }else{$scope[$protocol]='unavailable';_DiscoveryCount native_unavailable}
        if (-not $nativeAvailable) {
            $scope.Phase='fallback'
            try {
                if ($null -eq $netstatLines) {
                    _DiscoveryCount fallback_calls
                    # A host can publish native status in the runspace global
                    # while a local variable shadows it. Clear both locations;
                    # an old unrelated command must not impersonate this result.
                    $local:LASTEXITCODE=$null
                    $global:LASTEXITCODE=$null
                    $netstatLines=@(netstat -ano 2>$null)
                    $nativeExit=if($local:LASTEXITCODE -is [int] -or $local:LASTEXITCODE -is [long]){$local:LASTEXITCODE}else{$global:LASTEXITCODE}
                    if($nativeExit -is [int] -or $nativeExit -is [long]){
                        $scope.FallbackExit=[long]$nativeExit
                        if($nativeExit -eq 0){$scope.Fallback='returned'}else{$scope.Fallback='nonzero';_DiscoveryCount fallback_nonzero -Uncertain}
                    }else{$scope.Fallback='status_unknown';_DiscoveryCount fallback_status_unknown -Uncertain}
                }
                foreach ($line in $netstatLines) {
                    _DiscoveryCount fallback_lines
                    $parts=([string]$line).Trim() -split '\s+'
                    if ($parts.Count -lt 4 -or $parts[0] -ine $protocol) { continue }
                    if ($protocol -eq 'TCP' -and ($parts.Count -lt 5 -or $parts[3] -ine 'LISTENING')) { continue }
                    if ($parts[1] -match ':(\d+)$' -and [int]$Matches[1] -in $ports) {
                        $ownerPid=0
                        if ([int]::TryParse($parts[-1],[ref]$ownerPid) -and $ownerPid -gt 0) { [void]$owners.Add($ownerPid) }
                    }
                }
            } catch {$scope.Fallback='failed';_DiscoveryCount fallback_failed -Uncertain}
        }
    }
    # Distinct owners on configured TCP/UDP ports are ambiguous. Do not pick
    # whichever endpoint happened to be returned first.
    _DiscoveryCount owners $owners.Count
    if ($owners.Count -eq 1) {
        $scope.Phase='process_lookup';_DiscoveryCount process_reads
        try { $proc=Get-Process -Id (@($owners)[0]) -ErrorAction Stop; if ($proc -and -not $proc.HasExited) {$scope.Decision='observed_candidate';_DiscoveryCount accepted;return $proc } }
        catch {if(Test-EccExpectedProcessMiss $_){_DiscoveryCount expected_missing}else{_DiscoveryCount process_failed -Uncertain}}
    }elseif($owners.Count -gt 1){$scope.Decision='ambiguous';_DiscoveryCount ambiguous_owners -Uncertain}
    if($scope.Decision -ne 'ambiguous'){$scope.Decision=if($scope.Uncertain){'unconfirmed'}else{'not_observed'}}
    return $null
    }catch{$scope.Outcome='failed';$scope.Uncertain=$true;throw}
    finally{_ExitServerDiscovery $lease $script:State}
}

function _FindLiveProcessForProfile {
    param([hashtable]$Profile)
    $lease=_EnterServerDiscovery live;$scope=$lease.Scope
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan1 = [Ecc.Diagnostics]::Begin('function:_FindLiveProcessForProfile', 'ServerManager.psm1:308', $null)
        try {
        if ($null -eq $Profile) { return $( $__eccDiagResult1 = $null; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 ) }

    $candidateNames = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $game=_GetIsolatedGame $Profile
    $matchesByPid=@{}

    $primaryProcessName = _CoalesceStr $Profile.ProcessName ''
    if (-not [string]::IsNullOrWhiteSpace($primaryProcessName) -and $seen.Add($primaryProcessName)) {
        $candidateNames.Add($primaryProcessName) | Out-Null
    }

    foreach ($hint in @(_GetProfileExeHints -Profile $Profile)) {
        if ([string]::IsNullOrWhiteSpace($hint)) { continue }
        $baseName = ''
        try { $baseName = [System.IO.Path]::GetFileNameWithoutExtension([string]$hint) } catch { $baseName = [string]$hint }
        if (-not [string]::IsNullOrWhiteSpace($baseName) -and $seen.Add($baseName)) {
            $candidateNames.Add($baseName) | Out-Null
        }
    }

    $folderPath = ''
    try { $folderPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.FolderPath '')) } catch { $folderPath = (_CoalesceStr $Profile.FolderPath '') }
    $needleFolder = if ($folderPath) { $folderPath.TrimEnd('\') } else { '' }
    if($game){
        $candidateNames.Clear()
        if($game -eq 'Valheim'){$candidateNames.Add('valheim_server')}
        else{foreach($runtime in 'java','javaw','ZuluPlatformx64Architecture'){$candidateNames.Add($runtime)}}
    }
    $genericNames = @('java','javaw','ZuluPlatformx64Architecture','powershell','pwsh','cmd','conhost')

    foreach ($name in @($candidateNames)) {
        $scope.Phase='process_lookup';_DiscoveryCount enumerations;$nameErrors=@()
        try {
            $namedProcesses=@(Get-Process -Name $name -ErrorAction SilentlyContinue -ErrorVariable nameErrors)
            foreach($lookupError in @($nameErrors)){if(Test-EccExpectedProcessMiss $lookupError){_DiscoveryCount expected_missing}else{_DiscoveryCount enumeration_failed -Uncertain}}
            foreach ($proc in $namedProcesses) {
                if (-not $proc -or $proc.HasExited) { continue }
                _DiscoveryCount candidates

                $procPath = ''
                $cmdLine = ''
                try { $procPath = "$($proc.Path)" } catch { $procPath = '';_DiscoveryCount identity_failed -Uncertain }
                # PowerShell property adapters can return null for a failing
                # getter without throwing. Retain missing-component evidence
                # even when the existing CIM fallback supplies a usable path.
                if(-not $procPath){_DiscoveryCount identity_empty -Uncertain}
                $scope.Phase='identity';_DiscoveryCount identity_reads
                try {
                    $cim = Get-CimInstance Win32_Process -Filter "ProcessId = $($proc.Id)" -ErrorAction Stop
                    if ($cim) {
                        if($cim.CreationDate -is [datetime]){
                            $snapshot=$cim.CreationDate.ToUniversalTime().Ticks
                            $started=$proc.StartTime.ToUniversalTime().Ticks
                            if(($snapshot-$snapshot%10L) -ne ($started-$started%10L)){_DiscoveryCount identity_failed -Uncertain;continue}
                        }
                        if (-not $procPath) { $procPath = "$($cim.ExecutablePath)" }
                        $cmdLine = "$($cim.CommandLine)"
                    }
                } catch { _DiscoveryCount identity_failed -Uncertain }
                if(-not $procPath -and -not $cmdLine){_DiscoveryCount identity_empty -Uncertain}

                $nameLower = ''
                try { $nameLower = $proc.ProcessName.ToLowerInvariant() } catch { $nameLower = '' }

                # Never claim generic host processes unless they also point back to this profile.
                if($game){
                    if(!(_TestGameCandidate $game $Profile $proc $procPath $cmdLine)){_DiscoveryCount weak_excluded;continue}
                    if($game -in 'Minecraft','Hytale' -and $cmdLine -match '(?:^|\s)-jar\s+(?:"([^"]+)"|(\S+))'){
                        # An explicit archive path is stronger than its shared
                        # basename. A sibling installation is not this profile.
                        $jar=if($Matches[1]){$Matches[1]}else{$Matches[2]}
                        if(!$needleFolder -or $jar -match '(^|[\\/])\.\.([\\/]|$)' -or
                            ([IO.Path]::IsPathRooted($jar) -and ![IO.Path]::GetFullPath($jar).StartsWith([IO.Path]::GetFullPath($needleFolder).TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase))){
                            _DiscoveryCount weak_excluded;continue
                        }
                    }
                    if(!$proc.StartTime -or (_TestForeignServerPid $script:State $Profile.Prefix $proc.Id)){_DiscoveryCount conflict_excluded -Uncertain;continue}
                    foreach($peer in @($script:State.Profiles.Values)){
                        if($peer.Prefix -ne $Profile.Prefix -and (_GetIsolatedGame $peer) -eq $game -and
                            (_TestGameCandidate $game $peer $proc $procPath $cmdLine)){_DiscoveryCount conflict_excluded -Uncertain}
                    }
                    $matchesByPid[$proc.Id]=$proc
                    continue
                }
                if (($genericNames -contains $nameLower) -and -not (_TestProfileFolderEvidence $cmdLine $needleFolder)) { if(-not $cmdLine){_DiscoveryCount identity_empty -Uncertain};_DiscoveryCount generic_excluded;continue }

                if ($nameLower -notin $genericNames -and (!$needleFolder -or !(_TestProfileFolderEvidence $procPath $needleFolder))) {
                    _DiscoveryCount weak_excluded
                    continue
                }
                if (!$proc.StartTime -or (_TestForeignServerPid $script:State $Profile.Prefix $proc.Id)) {_DiscoveryCount conflict_excluded -Uncertain;continue}
                $matchesByPid[$proc.Id]=$proc
            }
        } catch { _DiscoveryCount enumeration_failed -Uncertain }
    }

    if($game -or $matchesByPid.Count){
        # A listening port cannot substitute for the server executable or main class.
        if($matchesByPid.Count -gt 1){_DiscoveryCount conflict_excluded -Uncertain}
        if((!$scope.Uncertain -or !$game) -and $matchesByPid.Count -eq 1){
            $scope.Decision='observed_candidate';_DiscoveryCount accepted
            return @($matchesByPid.Values)[0]
        }
        return $null
    }
    $portProc = _FindListeningProcessForProfile -Profile $Profile
    if ($portProc -and -not $portProc.HasExited) {
        $portProcName = ''
        $portProcPath = ''
        $portProcCmdLine = ''
        try { $portProcName = $portProc.ProcessName.ToLowerInvariant() } catch { $portProcName = '' }
        try { $portProcPath = "$($portProc.Path)" } catch { $portProcPath = '';_DiscoveryCount identity_failed -Uncertain }
        if(-not $portProcPath){_DiscoveryCount identity_empty -Uncertain}
        $scope.Phase='identity';_DiscoveryCount identity_reads
        try {
            $cim = Get-CimInstance Win32_Process -Filter "ProcessId = $($portProc.Id)" -ErrorAction Stop
            if ($cim) {
                if($cim.CreationDate -is [datetime]){
                    $snapshot=$cim.CreationDate.ToUniversalTime().Ticks
                    $started=$portProc.StartTime.ToUniversalTime().Ticks
                    if(($snapshot-$snapshot%10L) -ne ($started-$started%10L)){_DiscoveryCount identity_failed -Uncertain;return $null}
                }
                if (-not $portProcPath) { $portProcPath = "$($cim.ExecutablePath)" }
                $portProcCmdLine = "$($cim.CommandLine)"
            }
        } catch { _DiscoveryCount identity_failed -Uncertain }
        if(-not $portProcPath -and -not $portProcCmdLine){_DiscoveryCount identity_empty -Uncertain}


        if (($genericNames -contains $portProcName) -and -not (_TestProfileFolderEvidence $portProcCmdLine $needleFolder)) {
            if(-not $portProcCmdLine){_DiscoveryCount identity_empty -Uncertain}
            $scope.Decision='excluded';_DiscoveryCount generic_excluded
            _LogThrottled -Key "FindLiveProcessPortFallback::$($Profile.GameName)::PID$($portProc.Id)" -Msg "[$($Profile.GameName)] Ignored generic process '$($portProc.ProcessName)' (PID $($portProc.Id)) from port fallback because it does not match the profile folder." -Level WARN -WindowSeconds 30
            return $( $__eccDiagResult1 = $null; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )
        }

        # A reused port cannot supply a missing executable identity.
        if($portProcName -notin $candidateNames -or
           ($portProcName -notin $genericNames -and !(_TestProfileFolderEvidence $portProcPath $needleFolder))){
            _DiscoveryCount weak_excluded
            return $null
        }
        if(!$portProc.StartTime -or (_TestForeignServerPid $script:State $Profile.Prefix $portProc.Id)){_DiscoveryCount conflict_excluded -Uncertain;return $null}
        $scope.Decision='observed_candidate';_DiscoveryCount accepted
        return $( $__eccDiagResult1 = $portProc; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )
    }

    $scope.Decision=if($scope.Uncertain){'unconfirmed'}else{'not_observed'}
    return $( $__eccDiagResult1 = $null; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan1, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan1) }
    }catch{$scope.Outcome='failed';$scope.Uncertain=$true;throw}
    finally{_ExitServerDiscovery $lease $script:State}
    }

function _ClearPendingAutoRestart {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if (-not $SharedState -or -not $SharedState.ContainsKey('PendingAutoRestarts')) { return }
    if ($SharedState.PendingAutoRestarts.ContainsKey($Prefix)) {
        $SharedState.PendingAutoRestarts.Remove($Prefix)
    }
}

function _ClearPendingScheduledRestart {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if (-not $SharedState -or -not $SharedState.ContainsKey('PendingScheduledRestarts')) { return }
    if ($SharedState.PendingScheduledRestarts.ContainsKey($Prefix)) {
        $SharedState.PendingScheduledRestarts.Remove($Prefix)
    }
}

function _ClearServerSessionCaches {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State,
        [switch]$ObservationsOnly
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    if (!$ObservationsOnly) {
        try { Stop-FikaHeadlessManager -Prefix $key -SharedState $SharedState | Out-Null } catch { }
        Remove-EccPzHeapLauncher -Prefix $key -SharedState $SharedState
        Remove-EccDesktopLaunchCopies $key $SharedState
    }
    $clearPalworldGlobals = $false
    foreach ($tableName in @(
        'LatestPlayers',
        'LatestPlayerCounts',
        'LatestPlayerObservedAt',
        'PlayerQueryState',
        'PlayerObservationHealth',
        'PlayerObservationTrace',
        'PlayerObservationPublication',
        'PlayersRequests',
        'PzObservedPlayerIds',
        'ServerStartNotified',
        'SatisfactoryConnectionCapture',
        'ValheimPlayerCapture',
        'RestJoinableNotified',
        'ReadinessHealth',
        'ServerDiscoveryStatus',
        'PalworldFeedState',
        'PalworldStateByPrefix',
        'PalworldPlayersByPrefix',
        'LastAutoSave',
        'RestFailCounts',
        'PlayerActivityState'
    )) {
        try {
            if ($SharedState.ContainsKey($tableName) -and $SharedState[$tableName] -and $SharedState[$tableName].ContainsKey($key)) {
                if ($tableName -in @('PalworldFeedState','PalworldStateByPrefix','PalworldPlayersByPrefix')) {
                    $clearPalworldGlobals = $true
                }
                $SharedState[$tableName].Remove($key) | Out-Null
            }
        } catch { }
    }

    if ($clearPalworldGlobals) {
        try {
            if ($SharedState.ContainsKey('PalworldState')) {
                $SharedState.Remove('PalworldState') | Out-Null
            }
        } catch { }
        try {
            if ($SharedState.ContainsKey('PalworldPlayers')) {
                $SharedState.Remove('PalworldPlayers') | Out-Null
            }
        } catch { }
    }

    try {
        if ($SharedState.ContainsKey('SentWarnings') -and $SharedState.SentWarnings) {
            foreach ($warnKey in @($SharedState.SentWarnings.Keys)) {
                if ("$warnKey" -match ('^'+[regex]::Escape($key)+'_\d+$')) {
                    $SharedState.SentWarnings.Remove($warnKey) | Out-Null
                }
            }
        }
    } catch { }

    try {
        if ($SharedState.ContainsKey('ShutdownFlags') -and $SharedState.ShutdownFlags) {
            $SharedState.ShutdownFlags[$key] = $false
        }
    } catch { }
}

function _NewPendingAutoRestart {
    param([int]$DelaySeconds,[int]$Attempt,[int]$MaxAttempts,[string]$ShutdownState,[guid]$OutcomeId=[guid]::Empty)
    $delay = [Math]::Max(0, $DelaySeconds)
    return @{
        DueAt = (Get-Date).AddSeconds($delay)
        DelaySeconds = $delay
        Attempt = $Attempt
        MaxAttempts = $MaxAttempts
        ShutdownState = $ShutdownState
        OriginId = $(if ($OutcomeId -ne [guid]::Empty) { $OutcomeId.ToString('N') } else { $null })
    }
}

function _PublishPendingAutoRestart {
    param($Prefix,$Profile,$SharedState,$Pending,[hashtable]$AdmissionReceipt)
    $delay = $Pending.DelaySeconds
    $attempt = $Pending.Attempt
    $maxAttempts = $Pending.MaxAttempts
    $detail = if ($Pending.ShutdownState -eq 'unconfirmed') {
        "Recovery check queued in ${delay}s; prior shutdown/cleanup completion is unconfirmed. Existing ownership guards still apply."
    } else {
        "Crash recovery queued. Restart in ${delay}s (attempt $attempt/$maxAttempts)."
    }
    Set-ServerRuntimeState -Prefix $Prefix -State 'waiting_restart' -Detail $detail -SharedState $SharedState
    if ($AdmissionReceipt) { $AdmissionReceipt.Publication='returned' }
    try { _Log "[$($Profile.GameName)] Auto-restart scheduled for $($Pending.DueAt.ToString('HH:mm:ss')) after ${delay}s delay (attempt $attempt/$maxAttempts)." -Level DEBUG }
    catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
}

function _SchedulePendingAutoRestart {
    param(
        [string]$Prefix,
        [object]$Profile,
        [hashtable]$SharedState,
        [int]$DelaySeconds,
        [int]$Attempt,
        [int]$MaxAttempts,
        [string]$ShutdownState='not_observed',
        [hashtable]$AdmissionReceipt,
        [guid]$OutcomeId=[guid]::Empty,
        [string]$CounterKey
    )
    Initialize-ServerManager -SharedState $SharedState
    $pending = _NewPendingAutoRestart $DelaySeconds $Attempt $MaxAttempts $ShutdownState $OutcomeId
    $pending.ProfileOwner=[WeakReference[object]]::new($Profile)
    $timers = $SharedState.PendingAutoRestarts
    [Threading.Monitor]::Enter($timers.SyncRoot)
    try {
        $hadPrior = $timers.Contains($Prefix)
        $prior = $timers[$Prefix]
        $timers[$Prefix] = $pending
        try {
            if ($CounterKey) { $SharedState.RestartCounters[$CounterKey] = $Attempt }
        } catch {
            if ($hadPrior) { $timers[$Prefix] = $prior } else { $timers.Remove($Prefix) }
            throw
        }
    } finally { [Threading.Monitor]::Exit($timers.SyncRoot) }
    if ($AdmissionReceipt) { $AdmissionReceipt.Queued=$true; $AdmissionReceipt.Publication='attempted' }
    _PublishPendingAutoRestart $Prefix $Profile $SharedState $pending $AdmissionReceipt
}

function _CompleteMonitoredServerExit {
    param([string]$Prefix,$Profile,[hashtable]$SharedState,$Entry,$MonitorDebug)
    $gate = _GetServerLifecycleGate $Prefix
    [Threading.Monitor]::Enter($gate)
    try {
        if ($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.ShutdownFlags[$Prefix] -or
            -not [object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile) -or
            -not [object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$Entry) -or
            $Entry.ContainsKey('StopProcessIdentities') -or
            ($null -ne $Profile.EnableAutoRestart -and -not $Profile.EnableAutoRestart)) { return }

        $now = Get-Date
        $intentional = $false
        $intentOwner=$null
        $intent=$Entry.StopIntent
        if ($intent -and $SharedState.StopRequestedAt.ContainsKey($Prefix)) {
            try {
                $requested = [datetime]$SharedState.StopRequestedAt[$Prefix]
                $age = ($now - $requested).TotalSeconds
                $intentional = ($intent.At -eq $requested -and $intent.Pid -eq $Entry.Pid -and $intent.Started -eq $Entry.StartTime -and
                    $intent.Owner.TryGetTarget([ref]$intentOwner) -and [object]::ReferenceEquals($Entry,$intentOwner) -and
                    $requested -ge [datetime]$Entry.StartTime -and $age -ge 0 -and ($age -le 120 -or $Entry.IntentionalExitObserved))
            } catch { }
        }
        $pending = $null
        if (-not $intentional) {
            $hour = $now.ToString('yyyyMMddHH')
            $key = "${Prefix}_$hour"
            $count = [int]$SharedState.RestartCounters[$key]
            $max = if ($null -eq $Profile.MaxRestartsPerHour) { 5 } else { [int]$Profile.MaxRestartsPerHour }
            if ($count -lt $max) {
                $delay = if ($null -eq $Profile.RestartDelaySeconds) { 10 } else { [int]$Profile.RestartDelaySeconds }
                $pending = _NewPendingAutoRestart $delay ($count + 1) $max 'not_observed'
                $pending.ProfileOwner=[WeakReference[object]]::new($Profile)
            }
        }

        # A delayed cleanup retry still belongs to this observed intentional exit.
        if ($intentional) { $Entry.IntentionalExitObserved = $true }
        # Leave the registration available for another visit if cleanup throws.
        _ClearServerSessionCaches -Prefix $Prefix -SharedState $SharedState
        $running = $SharedState.RunningServers
        [Threading.Monitor]::Enter($running.SyncRoot)
        try {
            if (-not [object]::ReferenceEquals($running[$Prefix],$Entry) -or
                -not [object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile)) { return }
            _ClearPendingScheduledRestart -Prefix $Prefix -SharedState $SharedState
            if ($pending) {
                $SharedState.PendingAutoRestarts[$Prefix] = $pending
                $SharedState.RestartCounters[$key] = $pending.Attempt
            } else {
                _ClearPendingAutoRestart -Prefix $Prefix -SharedState $SharedState
            }
            $running.Remove($Prefix)
            $SharedState.StopRequestedAt.Remove($Prefix)
        } finally { [Threading.Monitor]::Exit($running.SyncRoot) }

        try {
            if ($pending) {
                _PublishPendingAutoRestart $Prefix $Profile $SharedState $pending
            } elseif ($intentional) {
                Set-ServerRuntimeState -Prefix $Prefix -State 'stopped' -Detail 'Server stopped by ECC.' -SharedState $SharedState
            } else {
                Set-ServerRuntimeState -Prefix $Prefix -State 'failed' -Detail "Auto-restart suspended after $count crashes this hour." -SharedState $SharedState
            }
        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    } finally { [Threading.Monitor]::Exit($gate) }

    $timestamp = $now.ToString('yyyy-MM-dd HH:mm:ss')
    if ($intentional) {
        try { $SharedState.LogQueue.Enqueue("[$timestamp][INFO][Monitor] $($Profile.GameName) stopped intentionally by ECC.") }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        return
    }

    $message = "[$timestamp][WARN][Monitor] $($Profile.GameName) exited unexpectedly."
    try { $SharedState.LogQueue.Enqueue($message) } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    try { Write-Host $message -ForegroundColor Yellow } catch { }
    if ($pending) {
        $event = 'crashed_retry'
        $values = @{DelaySeconds=$pending.DelaySeconds; Attempt=$pending.Attempt; MaxAttempts=$max}
        try { Write-EccActivityDebug $MonitorDebug ('action:'+$Prefix) ('scheduled|'+$hour+'|'+$pending.Attempt) 'monitor-crash-restart-scheduled' $pending.Attempt } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    } else {
        $event = 'crash_suspended'
        $values = @{Count=$count}
        $warning = "[$timestamp][WARN][Monitor] $($Profile.GameName) crashed $count times this hour (max $max). Auto-restart suspended."
        try { $SharedState.LogQueue.Enqueue($warning) } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        try { Write-EccActivityDebug $MonitorDebug ('action:'+$Prefix) ('suspended|'+$hour+'|'+$count) 'monitor-restart-suspended' $count } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    }
    try { $SharedState.WebhookQueue.Enqueue((New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event $event -Values $values)) }
    catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
}

function _GetRecoveryEntryState {
    param($Table,[string]$Prefix)
    # Read the published entry only. A registration says nothing about process liveness.
    if ($Table -is [Collections.IDictionary]) {
        try {
            if (-not $Table.Contains($Prefix)) { return 'absent' }
            $entry = $Table.get_Item($Prefix)
            if ($entry -is [Collections.IDictionary] -or $entry -is [pscustomobject]) { return 'present' }
        } catch { }
    }
    return 'unknown'
}

function _TestRestartAuthority($SharedState,$Prefix,$Profile,$Pending,[switch]$Scheduled){
    if ($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.ShutdownFlags[$Prefix] -or
        ![object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile)){return $false}
    if($null -ne $Pending -and ($Pending.DueAt -isnot [datetime] -or $Pending.Attempt -isnot [int] -or
        $Pending.MaxAttempts -isnot [int] -or $Pending.Attempt -lt 1 -or $Pending.Attempt -gt $Pending.MaxAttempts)){return $false}
    if($Pending.ProfileOwner){
        $owner=$null
        if(!$Pending.ProfileOwner.TryGetTarget([ref]$owner) -or ![object]::ReferenceEquals($owner,$Profile)){return $false}
    }
    if($Scheduled){
        return ($SharedState.Settings.ScheduledRestartEnabled -ne $false -and $Profile.ScheduledRestartEnabled -ne $false)
    }
    return ($Profile.EnableAutoRestart -ne $false)
}

function _ProcessPendingAutoRestart {
    param(
        [string]$Prefix,
        [object]$Profile,
        [hashtable]$SharedState
    )

    if (-not $SharedState -or -not $SharedState.ContainsKey('PendingAutoRestarts')) { return $false }
    if (-not $SharedState.PendingAutoRestarts.ContainsKey($Prefix)) { return $false }

    $gate=_GetServerLifecycleGate $Prefix
    if(![Threading.Monitor]::TryEnter($gate)){return $true}
    try{
    $pending = $SharedState.PendingAutoRestarts[$Prefix]
    if ($null -eq $pending) {
        _ClearPendingAutoRestart -Prefix $Prefix -SharedState $SharedState
        return $false
    }
    if(!(_TestRestartAuthority $SharedState $Prefix $Profile $pending)){
        if([object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile)){_ClearPendingAutoRestart $Prefix $SharedState}
        return $true
    }
    $originId=[guid]::Empty
    [void][guid]::TryParse([string]$pending.OriginId,[ref]$originId)

    if ($SharedState.RunningServers.ContainsKey($Prefix)) {
        $receipt=_NewLifecycleOutcome recovery $SharedState $Prefix $originId
        $receipt.Phase='ownership_gate';$receipt.Recovery='ownership_blocked';$receipt.Outcome='recovery_handled'
        $receipt.RuntimePublication='attempted'
        try{
        _ClearPendingAutoRestart -Prefix $Prefix -SharedState $SharedState
        if($pending.ShutdownState -eq 'unconfirmed'){
            Set-ServerRuntimeState -Prefix $Prefix -State 'blocked' -Detail 'Prior shutdown/cleanup is unconfirmed and server ownership is still registered; no replacement launch was attempted.' -SharedState $SharedState
        }else{
            # The registration cancels this wait. Only independent evidence changes readiness.
            Clear-ServerRuntimeState -Prefix $Prefix -SharedState $SharedState -OnlyIfState waiting_restart
        }
        $receipt.RuntimePublication='returned'
        return $true
        }catch{$receipt.Error=$_;$receipt.FailurePhase=$receipt.Phase;$receipt.Failure=Get-EccHttpFailureKind $_;$receipt.Outcome='interrupted';throw}
        finally{$receipt.After=_GetLifecyclePublishedOwnership $SharedState $Prefix;_PublishLifecycleOutcome $receipt $SharedState}
    }

    $dueAt = $null
    try { $dueAt = [datetime]$pending.DueAt } catch { $dueAt = $null }
    if ($null -eq $dueAt) {
        $dueAt = Get-Date
    }

    if ((Get-Date) -lt $dueAt) {
        return $true
    }

    $attempt = 1
    $maxAttempts = 1
    try { $attempt = [int]$pending.Attempt } catch { }
    try { $maxAttempts = [int]$pending.MaxAttempts } catch { }

    $receipt=_NewLifecycleOutcome recovery $SharedState $Prefix $originId
    $receipt.Attempt=[long]$attempt;$receipt.Maximum=[long]$maxAttempts
    try{
    $receipt.Phase='restart_call'
    Initialize-ServerManager -SharedState $SharedState
    # Consume this exact timer before dispatch, even if Start throws or pumps a nested monitor tick.
    if(![object]::ReferenceEquals($SharedState.PendingAutoRestarts[$Prefix],$pending) -or
        !(_TestRestartAuthority $SharedState $Prefix $Profile $pending)){return $true}
    _ClearPendingAutoRestart $Prefix $SharedState
    if($SharedState.PendingScheduledRestarts[$Prefix] -or $SharedState.RunningServers[$Prefix]){return $true}
    $receipt.Launch='attempted'
    $startResult = Start-GameServer -Prefix $Prefix -IsAutoRestart
    $receipt.Launch=if($startResult -is [bool]){if($startResult){'reported_started'}else{'reported_failed'}}elseif($startResult -is [string] -and $startResult -eq 'already_running'){'already_running'}else{'unknown_return'}
    if ($receipt.Launch -in 'reported_started','already_running') {
        $receipt.Phase='recovery_cleanup';$receipt.Recovery='start_returned';$receipt.Outcome='recovery_handled'
        return $true
    }

    if ($SharedState.RunningServers.ContainsKey($Prefix)) {
        # Setup can fail after registration. The existing ownership gate would
        # refuse another launch. Preserve the setup result and end this wait.
        $receipt.Phase='ownership_gate';$receipt.Recovery='ownership_blocked';$receipt.Outcome='recovery_handled'
        return $true
    }

    if($SharedState.PendingAutoRestarts[$Prefix] -or $SharedState.PendingScheduledRestarts[$Prefix] -or
        !(_TestRestartAuthority $SharedState $Prefix $Profile $pending)){return $true}
    if ($attempt -ge $maxAttempts) {
        $receipt.Recovery='exhausted';$receipt.Outcome='recovery_handled'
        Set-ServerRuntimeState -Prefix $Prefix -State failed -Detail "Automatic recovery exhausted after $attempt attempt(s). Check the server before retrying." -SharedState $SharedState
        return $true
    }
    $attempt++
    $retryDelaySeconds = 15
    $receipt.Phase='retry_admission'
    $SharedState.PendingAutoRestarts[$Prefix] = @{
        DueAt       = (Get-Date).AddSeconds($retryDelaySeconds)
        DelaySeconds= $retryDelaySeconds
        Attempt     = $attempt
        MaxAttempts = $maxAttempts
        ShutdownState = $pending.ShutdownState
        OriginId = $pending.OriginId
        ProfileOwner = [WeakReference[object]]::new($Profile)
    }
    $SharedState.RestartCounters["${Prefix}_$((Get-Date).ToString('yyyyMMddHH'))"]=$attempt
    $receipt.Recovery='retry_queued'
    $receipt.RuntimePublication='attempted'
    Set-ServerRuntimeState -Prefix $Prefix -State 'waiting_restart' -Detail ("Restart attempt failed. Retrying in {0}s (attempt {1}/{2})." -f $retryDelaySeconds, $attempt, $maxAttempts) -SharedState $SharedState
    $receipt.Recovery='retry_queued';$receipt.Outcome='recovery_handled';$receipt.RuntimePublication='returned'
    try { _Log "[$($Profile.GameName)] Auto-restart attempt $attempt/$maxAttempts failed to start. Retrying in ${retryDelaySeconds}s." -Level WARN }
    catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    return $true
    }catch{if($receipt.Launch -eq 'attempted'){$receipt.Launch='threw'};$receipt.Error=$_;$receipt.FailurePhase=$receipt.Phase;$receipt.Failure=Get-EccHttpFailureKind $_;$receipt.Outcome='interrupted';throw}
    finally{$receipt.After=_GetLifecyclePublishedOwnership $SharedState $Prefix;_PublishLifecycleOutcome $receipt $SharedState}
    }finally{[Threading.Monitor]::Exit($gate)}
}

function _WriteScheduledRestartNotice {
    param($SharedState,$Profile,[string]$Prefix,[string]$Message,[string]$Level='INFO',
        [switch]$ProgramLog,[switch]$GameLog,[string]$Event,[hashtable]$Values)
    # A sink can throw after accepting a message. Never retry a lifecycle action or notice here.
    if ($ProgramLog) {
        try { _Log "[$($Profile.GameName)] $Message" -Level $Level }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    }
    if ($GameLog) {
        try { _GameLog -Prefix $Prefix -Line "[$Level] $Message" }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    }
    if ($Event) {
        try { _Webhook (New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event $Event -Values $Values) }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    }
}

function _StartScheduledRestartProcess {
    param([string]$Prefix,$Profile,[hashtable]$SharedState)

    $result = Start-GameServer -Prefix $Prefix -LaunchNoticeEvent 'scheduled_restart_done'
    # True means the scheduler has handled this launch attempt. Only the
    # independent readiness path owns the JOINABLE announcement.
    if ($result -is [bool] -and $result) {
        return $true
    }
    if ($result -is [string] -and $result -eq 'already_running') {
        _WriteScheduledRestartNotice $SharedState $Profile $Prefix 'Scheduled restart found a process already running. This attempt did not launch a replacement or verify player readiness.' -GameLog
        return $true
    }
    if ($SharedState.RunningServers.ContainsKey($Prefix)) {
        _WriteScheduledRestartNotice $SharedState $Profile $Prefix 'Scheduled restart launch or setup was unconfirmed. ECC retains a server registration. Check the process and its log before retrying.' WARN -ProgramLog -GameLog
        return $true
    }
    return $false
}

function _SchedulePendingScheduledRestart {
    param(
        [string]$Prefix,
        [object]$Profile,
        [hashtable]$SharedState,
        [int]$DelaySeconds,
        [int]$Attempt,
        [int]$MaxAttempts
    )

    Initialize-ServerManager -SharedState $SharedState

    $delay = [Math]::Max(0, $DelaySeconds)
    $dueAt = (Get-Date).AddSeconds($delay)
    $SharedState.PendingScheduledRestarts[$Prefix] = @{
        ProfileOwner = [WeakReference[object]]::new($Profile)
        DueAt       = $dueAt
        DelaySeconds= $delay
        Attempt     = $Attempt
        MaxAttempts = $MaxAttempts
    }

    try {
        Set-ServerRuntimeState -Prefix $Prefix -State 'waiting_restart' -Detail ("Scheduled restart retry in {0}s (attempt {1}/{2})." -f $delay, $Attempt, $MaxAttempts) -SharedState $SharedState
    } finally {
        _WriteScheduledRestartNotice $SharedState $Profile $Prefix "Scheduled restart recovery retry queued for $($dueAt.ToString('HH:mm:ss')) after ${delay}s delay (attempt $Attempt/$MaxAttempts)." WARN -ProgramLog -GameLog -Event scheduled_restart_retry -Values @{
            DelaySeconds=$delay; Attempt=$Attempt; MaxAttempts=$MaxAttempts
        }
    }
}

function _ProcessPendingScheduledRestart {
    param(
        [string]$Prefix,
        [object]$Profile,
        [hashtable]$SharedState
    )

    if (-not $SharedState -or -not $SharedState.ContainsKey('PendingScheduledRestarts')) { return $false }
    if (-not $SharedState.PendingScheduledRestarts.ContainsKey($Prefix)) { return $false }

    $gate=_GetServerLifecycleGate $Prefix
    if(![Threading.Monitor]::TryEnter($gate)){return $true}
    try{
    $pending = $SharedState.PendingScheduledRestarts[$Prefix]
    if ($null -eq $pending) {
        _ClearPendingScheduledRestart -Prefix $Prefix -SharedState $SharedState
        return $false
    }

    if(!(_TestRestartAuthority $SharedState $Prefix $Profile $pending -Scheduled)){
        if([object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile)){_ClearPendingScheduledRestart $Prefix $SharedState}
        return $true
    }
    if ($SharedState.RunningServers.ContainsKey($Prefix)) {
        _ClearPendingScheduledRestart -Prefix $Prefix -SharedState $SharedState
        if (-not ($SharedState.PendingAutoRestarts -and $SharedState.PendingAutoRestarts.ContainsKey($Prefix))) {
            Clear-ServerRuntimeState -Prefix $Prefix -SharedState $SharedState -OnlyIfState waiting_restart
        }
        _WriteScheduledRestartNotice $SharedState $Profile $Prefix 'ECC skipped the scheduled retry because a server registration exists. Player readiness was not checked.' -GameLog
        return $true
    }

    $dueAt = $null
    try { $dueAt = [datetime]$pending.DueAt } catch { $dueAt = $null }
    if ($null -eq $dueAt) {
        $dueAt = Get-Date
    }

    if ((Get-Date) -lt $dueAt) {
        return $true
    }

    $attempt = 1
    $maxAttempts = 1
    try { $attempt = [int]$pending.Attempt } catch { }
    try { $maxAttempts = [int]$pending.MaxAttempts } catch { }

    Initialize-ServerManager -SharedState $SharedState
    if(![object]::ReferenceEquals($SharedState.PendingScheduledRestarts[$Prefix],$pending) -or
        !(_TestRestartAuthority $SharedState $Prefix $Profile $pending -Scheduled)){return $true}
    _ClearPendingScheduledRestart $Prefix $SharedState
    _ClearPendingAutoRestart $Prefix $SharedState
    if ($SharedState.RunningServers[$Prefix] -or (_StartScheduledRestartProcess $Prefix $Profile $SharedState)){return $true}
    if ($SharedState.PendingAutoRestarts[$Prefix] -or $SharedState.PendingScheduledRestarts[$Prefix] -or
        !(_TestRestartAuthority $SharedState $Prefix $Profile $pending -Scheduled)){return $true}

    if ($attempt -ge $maxAttempts) {
        Set-ServerRuntimeState -Prefix $Prefix -State 'failed' -Detail ("Scheduled restart recovery exhausted after {0} attempt(s) without a confirmed launch." -f $attempt) -SharedState $SharedState
        _WriteScheduledRestartNotice $SharedState $Profile $Prefix "Scheduled restart recovery exhausted after $attempt attempt(s) without a confirmed launch." WARN -ProgramLog -GameLog -Event scheduled_restart_failed -Values @{
            Attempt = $attempt
        }
        return $true
    }

    $nextAttempt = $attempt + 1
    $retryDelaySeconds = 15
    _SchedulePendingScheduledRestart -Prefix $Prefix -Profile $Profile -SharedState $SharedState -DelaySeconds $retryDelaySeconds -Attempt $nextAttempt -MaxAttempts $maxAttempts
    return $true
    }finally{[Threading.Monitor]::Exit($gate)}
}

# ---------------------------------------------------------------------------
#  Rebuild RunningServers from live processes (used at startup)
# ---------------------------------------------------------------------------
function Sync-RunningServersFromProcesses {
    param([hashtable]$SharedState,[switch]$RequireProfileEvidence,[hashtable]$MonitorExitedEntries)
    $lease=_EnterServerDiscovery sync;$scope=$lease.Scope
    try{

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan2 = [Ecc.Diagnostics]::Begin('function:Sync-RunningServersFromProcesses', 'ServerManager.psm1:685', $null)
        try {
        Initialize-ServerManager -SharedState $SharedState

    $count = 0

    # Native jobs recover their exact owned children before generic discovery.
    foreach($jobKey in @($SharedState.PriorityLaunchJobs.Keys)){
        if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$jobKey]){continue}
        if($jobKey -like '*:Server'){[void](_GetNativeServerStatus ($jobKey.Substring(0,$jobKey.Length-7)) -RetainExitedEntry:$RequireProfileEvidence)}
    }
    $claimedPids = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach($failedBinding in @($SharedState.FailedPriorityLaunches.Values)){
        if($failedBinding.Process){[void]$claimedPids.Add([int]$failedBinding.Process.Id)}
        elseif($failedBinding.Owner.CreatedProcessId -gt 0){[void]$claimedPids.Add([int]$failedBinding.Owner.CreatedProcessId)}
    }
    # Reserve existing ownership before discovering any other profile, regardless
    # of hashtable iteration order. Native launch jobs include child Java PIDs.
    foreach ($jobKey in @($SharedState.PriorityLaunchJobs.Keys)) {
        if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$jobKey]){continue}
        $job=$SharedState.PriorityLaunchJobs[$jobKey]
        if ($job.Owner) { foreach ($member in $job.Owner.Snapshot()) { [void]$claimedPids.Add([int]$member.Pid) } }
    }
    foreach ($entryKey in @($SharedState.RunningServers.Keys)) {
        if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$entryKey+':Server']){continue}
        $entry=$SharedState.RunningServers[$entryKey]
        if (-not $entry -or $entry.NativeExitObserved) { continue }
        _DiscoveryCount process_reads
        try { $owned = Get-Process -Id $entry.Pid -ErrorAction Stop; if (-not $owned.HasExited) { [void]$claimedPids.Add([int]$owned.Id) } }
        catch {if(Test-EccExpectedProcessMiss $_){_DiscoveryCount expected_missing}else{_DiscoveryCount process_failed -Uncertain;[void]$claimedPids.Add([int]$entry.Pid)}}
    }
    $identityCache = @{}
    $portOwnerCache = @{}

    function _GetProcessMatchScore {
        param(
            [object]$Profile,
            [System.Diagnostics.Process]$Process
        )

        if ($null -eq $Profile -or $null -eq $Process) { return -1 }

        $score = 0
        $folderPath = ''
        $exeName = ''
        $exeHints = @()
        $procPath = ''
        $cmdLine = ''

        try { $folderPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.FolderPath '')) } catch { $folderPath = (_CoalesceStr $Profile.FolderPath '') }
        $exeName = _CoalesceStr $Profile.Executable ''
        $exeHints = _GetProfileExeHints -Profile $Profile

        if ($identityCache.ContainsKey([int]$Process.Id)) {
            $procPath = $identityCache[[int]$Process.Id].Path
            $cmdLine = $identityCache[[int]$Process.Id].CommandLine
        } else {
            try { $procPath = "$($Process.Path)" } catch { $procPath = '';_DiscoveryCount identity_failed -Uncertain }
            if(-not $procPath){_DiscoveryCount identity_empty -Uncertain}
            _DiscoveryCount identity_reads
            try {
                $cim = Get-CimInstance Win32_Process -Filter "ProcessId = $($Process.Id)" -ErrorAction Stop
                if ($cim) {
                    if (-not $procPath) { $procPath = "$($cim.ExecutablePath)" }
                    $cmdLine = "$($cim.CommandLine)"
                }
            } catch { _DiscoveryCount identity_failed -Uncertain }
            if(-not $procPath -and -not $cmdLine){_DiscoveryCount identity_empty -Uncertain}
            $identityCache[[int]$Process.Id] = @{Path=$procPath;CommandLine=$cmdLine}
        }

        $needleFolder = if ($folderPath) { $folderPath.TrimEnd('\') } else { '' }

        $game=_GetIsolatedGame $Profile
        if($game -and !(_TestGameCandidate $game $Profile $Process $procPath $cmdLine)){return -1}
        if ($procPath -and $needleFolder -and (_TestProfileFolderEvidence $procPath $needleFolder)) {
            $score += 100
        }

        if ($cmdLine -and $needleFolder -and (_TestProfileFolderEvidence $cmdLine $needleFolder)) {
            $score += 80
        }

        $genericNames = @('java','javaw','ZuluPlatformx64Architecture','powershell','pwsh','cmd','conhost')
        $processNameLower = ''
        try { $processNameLower = $Process.ProcessName.ToLowerInvariant() } catch { $processNameLower = '' }
        $isGenericHost = ($genericNames -contains $processNameLower)
        # An ordinary executable basename is shared across installations.
        # Require its own path under this profile, even on port fallback.
        if (!$game -and !$isGenericHost) {
            if (!(_TestProfileFolderEvidence $procPath $needleFolder)) {return -1}
            if ($Profile.ProcessName) {
                if ($processNameLower -ne $Profile.ProcessName) {return -1}
            } elseif (!$exeName -or [IO.Path]::GetFileNameWithoutExtension($exeName) -ne $processNameLower) {return -1}
        }
        if($processNameLower -in 'java','javaw'){
            $cmdLine=$cmdLine -replace '^\s*(?:"(?:[^"]*[\\/])?(?:javaw?|ZuluPlatformx64Architecture)(?:\.exe)?"|(?:[^\s"]*[\\/])?(?:javaw?|ZuluPlatformx64Architecture)(?:\.exe)?)(?:\s+|$)',''
        }
        # A shared/bundled runtime path alone does not identify its Java server.
        if ($isGenericHost) {if(-not $cmdLine){_DiscoveryCount identity_empty -Uncertain};$score = if (_TestProfileFolderEvidence $cmdLine $needleFolder) { 80 } else { 0 } }

        if ($exeName -and -not $isGenericHost) {
            if ($procPath -and $procPath.IndexOf($exeName, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                $score += 70
            }
            if ($cmdLine -and $cmdLine.IndexOf($exeName, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                $score += 70
            }
        }

        if ($exeHints.Count -gt 0) {
            $matchedPathHint = $false
            $matchedCmdHint = $false
            foreach ($exeHint in @($exeHints)) {
                $hintValue = ''
                try { $hintValue = [string]$exeHint } catch { $hintValue = '' }
                $hintIsGeneric = (_IsGenericHostHint -Hint $hintValue)
                if ($hintIsGeneric) { continue }
                # Generic runtime names were excluded above. JAR filenames and
                # Java main classes remain valid profile-specific evidence.

                if (-not $isGenericHost -and -not $matchedPathHint -and $procPath -and (_TestTextMatchesExecutableHint -Text $procPath -Hint $exeHint)) {
                    $score += 60
                    $matchedPathHint = $true
                }
                if (-not $matchedCmdHint -and $cmdLine -and (_TestTextMatchesExecutableHint -Text $cmdLine -Hint $exeHint)) {
                    $score += 60
                    $matchedCmdHint = $true
                }
                if ($matchedPathHint -and $matchedCmdHint) { break }
            }
        }

        if($game -and !$score){$score=60}
        if ($score -eq 0) {
            if ($isGenericHost) {
                return -1
            }
            return 1
        }

        # Port ownership supports an already-compatible server identity; it
        # cannot turn an unrelated Java program into this profile's server.
        $profileKey = [string]$Profile.Prefix + '|' + $folderPath
        if (-not $portOwnerCache.ContainsKey($profileKey)) {
            $owner = _FindListeningProcessForProfile -Profile $Profile
            $portOwnerCache[$profileKey] = if ($owner) { [int]$owner.Id } else { 0 }
        }
        if ($score -gt 1 -and $portOwnerCache[$profileKey] -eq [int]$Process.Id) { $score += 50 }
        return $score
    }

    foreach ($pfx in @($SharedState.Profiles.Keys)) {
        $staleEntry=$null
        try{
        $scope.Phase='reconcile';_DiscoveryCount profiles
        $profile = $SharedState.Profiles[$pfx]
        if ($null -eq $profile) { continue }
        if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$pfx+':Server']){_DiscoveryCount retained_uncertain -Uncertain;_SetDiscoveryRuntimeUnconfirmed $pfx $SharedState;continue}

        # If we already track a live PID, leave it alone
        if ($SharedState.RunningServers.ContainsKey($pfx)) {
            $entry = $SharedState.RunningServers[$pfx]
            if($entry.NativeExitObserved){continue}
            $nativeStatus=_GetNativeServerStatus $pfx -RetainExitedEntry:$RequireProfileEvidence
            if($null -ne $nativeStatus){
                if($nativeStatus.Running){
                    foreach($member in $SharedState.PriorityLaunchJobs[$pfx+':Server'].Owner.Snapshot()){[void]$claimedPids.Add([int]$member.Pid)}
                }
                continue
            }
            # A partially stopped tree remains tracked until its resources and descendants are confirmed gone.
            if($entry -and $entry.ContainsKey('StopProcessIdentities')) {
                foreach($identity in $entry.StopProcessIdentities){if(_TestProcessIdentityAlive $identity){[void]$claimedPids.Add([int]$identity.Pid)}}
                continue
            }
            $live = $null
            $lookupUnknown=$false;_DiscoveryCount process_reads
            try {
                $live = Get-Process -Id $entry.Pid -ErrorAction Stop
                if($live -and !$live.HasExited -and
                    !(_TestTrackedServerProcess $SharedState $pfx $entry $live)){
                    $live=$null;$lookupUnknown=$true;_DiscoveryCount identity_failed -Uncertain
                }
            } catch {
                $live = $null
                if(Test-EccExpectedProcessMiss $_){_DiscoveryCount expected_missing}else{$lookupUnknown=$true;_DiscoveryCount process_failed -Uncertain}
            }
            if ($live -and -not $live.HasExited) { [void]$claimedPids.Add([int]$live.Id); continue }
            if($lookupUnknown){[void]$claimedPids.Add([int]$entry.Pid);_DiscoveryCount retained_uncertain;_SetDiscoveryRuntimeUnconfirmed $pfx $SharedState;continue}
            $tracePid = $null
            $traceStart = $null
            try { $tracePid = $entry.Pid } catch { $tracePid = $null }
            try { $traceStart = $entry.StartTime } catch { $traceStart = $null }
            _TraceServerRehydrationDecision -Prefix $pfx -Phase 'sync-running' -Action 'check-stale-entry' -Reason 'tracked PID lookup did not observe a live process; candidate checks still pending' -Fields @{
                pid = $tracePid
                start = $traceStart
            } -SharedState $SharedState
            # Keep the old binding until all existing candidate probes return.
            # A later failed/ambiguous fallback must not turn this into absence.
            $staleEntry=$entry
        }

        $procName = _CoalesceStr $profile.ProcessName ''
        $game=_GetIsolatedGame $profile
        if($game -eq 'Valheim'){$procName='valheim_server'}
        elseif($game){$procName=@('java','javaw','ZuluPlatformx64Architecture')}
        $usingPortFallback = $false
        if (-not $procName) {
            $portProc = _FindListeningProcessForProfile -Profile $profile
            if ($portProc -and -not $portProc.HasExited -and -not $claimedPids.Contains([int]$portProc.Id)) {
                $procs = @($portProc)
                $usingPortFallback = $true
            } else {
                continue
            }
        } else {
            _DiscoveryCount enumerations;$nameErrors=@()
            $procs = @(Get-Process -Name $procName -ErrorAction SilentlyContinue -ErrorVariable nameErrors)
            foreach($lookupError in @($nameErrors)){if(Test-EccExpectedProcessMiss $lookupError){_DiscoveryCount expected_missing}else{_DiscoveryCount enumeration_failed -Uncertain}}
            if (-not $procs) {
                $portProc = _FindListeningProcessForProfile -Profile $profile
                if ($portProc -and -not $portProc.HasExited -and -not $claimedPids.Contains([int]$portProc.Id)) {
                    $procs = @($portProc)
                    $usingPortFallback = $true
                } else {
                    continue
                }
            }
        }


        $portMatchedPid = $null
        try {
            $portProcForScore = _FindListeningProcessForProfile -Profile $profile
            if ($portProcForScore) { $portMatchedPid = [int]$portProcForScore.Id }
        } catch { $portMatchedPid = $null }

        $candidates = foreach ($candidate in $procs) {
            _DiscoveryCount candidates
            if ($claimedPids.Contains([int]$candidate.Id)) {_DiscoveryCount claimed_excluded;continue }
            if ($usingPortFallback -and !$game -and $procName -and $candidate.ProcessName -ne $procName) {_DiscoveryCount weak_excluded;continue}

            $score = _GetProcessMatchScore -Profile $profile -Process $candidate
            if ($score -lt 0 -or ($RequireProfileEvidence -and $score -le 1)) {_DiscoveryCount weak_excluded;continue }
            # Refuse shared hints such as server.jar when another profile has
            # equal or stronger evidence. Profile iteration order is not identity.
            $ambiguous = $false
            $tiedEvidence = $false
            foreach ($otherKey in @($SharedState.Profiles.Keys)) {
                if ($otherKey -eq $pfx) { continue }
                $other = $SharedState.Profiles[$otherKey]
                if (-not $other) { continue }
                $otherName = _CoalesceStr $other.ProcessName ''
                if ($otherName -and $otherName -ine $candidate.ProcessName -and !(_GetIsolatedGame $other)) { continue }
                $otherScore=_GetProcessMatchScore -Profile $other -Process $candidate
                if ($otherScore -ge $score) { $ambiguous = $true;$tiedEvidence=($otherScore -eq $score); break }
            }
            if ($ambiguous) {if($tiedEvidence){_DiscoveryCount conflict_excluded -Uncertain}else{_DiscoveryCount weak_excluded};continue }

            # A listening port alone is not enough to override an explicitly
            # configured process identity. Ports can be reused or shared by an
            # unrelated game (Palworld has been observed owning Minecraft's
            # configured port). Require folder, command-line, executable, or
            # hint evidence before accepting an incompatible port owner.
            if ($usingPortFallback -and $procName -and $score -le 1) {_DiscoveryCount weak_excluded;continue }

            $candidateStart = Get-Date 0
            try { $candidateStart = $candidate.StartTime } catch { $candidateStart = Get-Date 0;_DiscoveryCount identity_failed -Uncertain }
            if($null -eq $candidateStart){_DiscoveryCount identity_empty -Uncertain;$candidateStart=Get-Date 0}
            if($candidateStart -eq (Get-Date 0)){_DiscoveryCount identity_failed -Uncertain;continue}
            [pscustomobject]@{
                Process = $candidate
                Score   = $score
                Start   = $candidateStart
            }
        }

        if (-not $candidates) { continue }
        if(@($candidates).Count -gt 1){_DiscoveryCount multiple_candidates}
        if(@($candidates).Count -gt 1){_DiscoveryCount conflict_excluded -Uncertain;continue}

        $proc = ($candidates | Sort-Object Score, Start -Descending | Select-Object -First 1).Process
        if ($null -eq $proc) { continue }
        [void]$claimedPids.Add([int]$proc.Id)

        $startTime = $null
        try { $startTime = $proc.StartTime } catch { _DiscoveryCount identity_failed -Uncertain }
        if(!$startTime -or $proc.HasExited -or $startTime -ne @($candidates)[0].Start){_DiscoveryCount identity_failed -Uncertain;continue}

        $srvLogPath = ''
        if ($null -ne $profile.ServerLogPath -and "$($profile.ServerLogPath)".Trim() -ne '') {
            $srvLogPath = "$($profile.ServerLogPath)".Trim()
        }

        $candidateEntry=@{Pid=$proc.Id;StartTime=$startTime;Process=$proc;ServerLogPath=$srvLogPath}
        # Discovery may overlap a launch, a shutdown or a reused PID.
        $gate=_GetServerLifecycleGate $pfx
        if(![Threading.Monitor]::TryEnter($gate)){_DiscoveryCount retained_uncertain -Uncertain;continue}
        try{
            $fresh=$null
            try{
                $fresh=Get-Process -Id $proc.Id -ErrorAction Stop
                if(!(_TestTrackedServerProcess $SharedState $pfx $candidateEntry $fresh)){_DiscoveryCount identity_failed -Uncertain;continue}
            }catch{_DiscoveryCount identity_failed -Uncertain;continue}
            finally{if($fresh -and ![object]::ReferenceEquals($fresh,$proc)){$fresh.Dispose()}}
            $running=$SharedState.RunningServers
            [Threading.Monitor]::Enter($running.SyncRoot)
            try{
                if(![object]::ReferenceEquals($running[$pfx],$staleEntry) -or
                   ![object]::ReferenceEquals($SharedState.Profiles[$pfx],$profile) -or $SharedState.ShutdownFlags[$pfx] -or
                   ($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$pfx+':Server'])){
                    _DiscoveryCount retained_uncertain -Uncertain;continue
                }
                $running[$pfx]=$candidateEntry
            }finally{[Threading.Monitor]::Exit($running.SyncRoot)}
            # A prefix or old online badge is not evidence for this new owner.
            _ClearServerSessionCaches $pfx $SharedState -ObservationsOnly
            _ResetPlayerActivityTracking -Prefix $pfx -SharedState $SharedState
            if($SharedState.StopRequestedAt){$SharedState.StopRequestedAt.Remove($pfx)}
            _ClearPendingAutoRestart $pfx $SharedState
            _ClearPendingScheduledRestart $pfx $SharedState
            Set-ServerRuntimeState -Prefix $pfx -State 'online' -Detail 'Detected running process. Player readiness is unverified.' -SharedState $SharedState
        }finally{[Threading.Monitor]::Exit($gate)}
        _TraceServerRehydrationDecision -Prefix $pfx -Phase 'sync-running' -Action 'reattach-reset' -Reason 'matched live process for profile' -Fields @{
            pid=$proc.Id;process=$proc.ProcessName;start=$startTime;preserve=$false
        } -SharedState $SharedState
        $count++
        _DiscoveryCount accepted
        _Log "[$($profile.GameName)] Detected running process '$($proc.ProcessName)' (PID $($proc.Id))"
        }catch{$scope.Uncertain=$true;throw}finally{
            if($staleEntry -and [object]::ReferenceEquals($SharedState.RunningServers[$pfx],$staleEntry)){
                if($scope.Uncertain){_DiscoveryCount retained_uncertain;_SetDiscoveryRuntimeUnconfirmed $pfx $SharedState}
                elseif ($null -ne $MonitorExitedEntries -and ($null -eq $profile.EnableAutoRestart -or $profile.EnableAutoRestart)) {
                    # The monitor still owns the decision about this exact registration.
                    $MonitorExitedEntries[$pfx] = $staleEntry
                } else {
                    $running=$SharedState.RunningServers
                    [Threading.Monitor]::Enter($running.SyncRoot)
                    try{
                        if([object]::ReferenceEquals($running[$pfx],$staleEntry) -and
                           [object]::ReferenceEquals($SharedState.Profiles[$pfx],$profile) -and !$SharedState.ShutdownFlags[$pfx]){
                            $running.Remove($pfx);_DiscoveryCount removed_entries
                        }
                    }finally{[Threading.Monitor]::Exit($running.SyncRoot)}
                }
            }
        }
    }

    $scope.Decision=if($count -gt 0){'observed_candidate'}elseif($scope.Uncertain){'unconfirmed'}else{'not_observed'}
    return $( $__eccDiagResult2 = $count; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan2, $__eccDiagResult2); $__eccDiagResult2 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan2, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan2) }
    }catch{$scope.Outcome='failed';$scope.Uncertain=$true;throw}
    finally{
        if($scope.Uncertain){foreach($uncertainPrefix in @($SharedState.Profiles.Keys)){_SetDiscoveryRuntimeUnconfirmed $uncertainPrefix $SharedState}}
        _ExitServerDiscovery $lease $SharedState
    }
    }

function Restore-ServerRuntimeStateFromSharedState {
    param([hashtable]$SharedState = $script:State)

    if (-not $SharedState) { return 0 }
    Initialize-ServerManager -SharedState $SharedState

    $restored = 0
    $now = Get-Date

    foreach ($prefix in @($SharedState.PendingAutoRestarts.Keys)) {
        if ([string]::IsNullOrWhiteSpace($prefix)) { continue }
        if ($SharedState.RunningServers.ContainsKey($prefix)) { continue }

        $pending = $null
        $dueAt = $null
        $attempt = 1
        $maxAttempts = 1
        try { $pending = $SharedState.PendingAutoRestarts[$prefix] } catch { $pending = $null }
        if ($null -eq $pending) { continue }
        try { $dueAt = [datetime]$pending.DueAt } catch { $dueAt = $null }
        try { $attempt = [int]$pending.Attempt } catch { $attempt = 1 }
        try { $maxAttempts = [int]$pending.MaxAttempts } catch { $maxAttempts = 1 }

        $detail = if ($dueAt) {
            "Crash recovery queued. Restart in {0} (attempt {1}/{2})." -f (_FormatCountdownShort -DueAt $dueAt), $attempt, $maxAttempts
        } else {
            "Crash recovery queued. Restart pending (attempt {0}/{1})." -f $attempt, $maxAttempts
        }

        Set-ServerRuntimeState -Prefix $prefix -State 'waiting_restart' -Detail $detail -SharedState $SharedState -PreserveSince
        _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-pending-auto-restart' -Reason 'rehydrated queued crash-recovery restart from shared state' -Fields @{
            due = $dueAt
            attempt = $attempt
            maxAttempts = $maxAttempts
        } -SharedState $SharedState
        $restored++
    }

    foreach ($prefix in @($SharedState.PendingScheduledRestarts.Keys)) {
        if ([string]::IsNullOrWhiteSpace($prefix)) { continue }
        if ($SharedState.RunningServers.ContainsKey($prefix)) { continue }

        $pending = $null
        $dueAt = $null
        $attempt = 1
        $maxAttempts = 1
        try { $pending = $SharedState.PendingScheduledRestarts[$prefix] } catch { $pending = $null }
        if ($null -eq $pending) { continue }
        try { $dueAt = [datetime]$pending.DueAt } catch { $dueAt = $null }
        try { $attempt = [int]$pending.Attempt } catch { $attempt = 1 }
        try { $maxAttempts = [int]$pending.MaxAttempts } catch { $maxAttempts = 1 }

        $detail = if ($dueAt) {
            "Scheduled restart retry in {0} (attempt {1}/{2})." -f (_FormatCountdownShort -DueAt $dueAt), $attempt, $maxAttempts
        } else {
            "Scheduled restart retry pending (attempt {0}/{1})." -f $attempt, $maxAttempts
        }

        Set-ServerRuntimeState -Prefix $prefix -State 'waiting_restart' -Detail $detail -SharedState $SharedState -PreserveSince
        _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-pending-scheduled-restart' -Reason 'rehydrated queued scheduled-restart retry from shared state' -Fields @{
            due = $dueAt
            attempt = $attempt
            maxAttempts = $maxAttempts
        } -SharedState $SharedState
        $restored++
    }

    foreach ($prefix in @($SharedState.RunningServers.Keys)) {
        if ([string]::IsNullOrWhiteSpace($prefix)) { continue }

        $profile = $null
        try {
            if ($SharedState.Profiles -and $SharedState.Profiles.ContainsKey($prefix)) {
                $profile = $SharedState.Profiles[$prefix]
            }
        } catch { $profile = $null }
        if ($null -eq $profile) { continue }

        $runtimeCode = ''
        try {
            $runtime = Get-ServerRuntimeState -Prefix $prefix -SharedState $SharedState
            if ($runtime) { $runtimeCode = [string]$runtime.Code }
        } catch { $runtimeCode = '' }
        $runtimeCode = $runtimeCode.ToLowerInvariant()
        if ($runtimeCode -in @('stopping','restarting','blocked','failed','startup_failed','idle_shutdown')) { continue }

        $activity = $null
        try { $activity = _UpdatePlayerActivityState -Prefix $prefix -Profile $profile -SharedState $SharedState } catch { $activity = $null }
        if ($null -eq $activity) { continue }
        if (-not [bool]$activity.DetectionSupported) { continue }

        $currentCount = 0
        try { $currentCount = [Math]::Max(0, [int]$activity.CurrentCount) } catch { $currentCount = 0 }
        $dueAt = $null
        try { if ($activity.ShutdownDueAt) { $dueAt = [datetime]$activity.ShutdownDueAt } } catch { $dueAt = $null }
        $pendingRule = ''
        try { $pendingRule = [string]$activity.PendingRule } catch { $pendingRule = '' }
        $pendingRule = $pendingRule.ToLowerInvariant()

        if ([bool]$activity.DetectionAvailable) {
            if ($currentCount -gt 0) {
                Set-ServerRuntimeState -Prefix $prefix -State 'online' -Detail ("{0} player(s) online." -f $currentCount) -SharedState $SharedState -PreserveSince
                _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-online' -Reason 'rehydrated live online state from trusted player data' -Fields @{
                    source = $activity.DetectionSource
                    count = $currentCount
                } -SharedState $SharedState
                $restored++
                continue
            }

            if ($pendingRule -eq 'first_player' -and $dueAt) {
                Set-ServerRuntimeState -Prefix $prefix -State 'waiting_first_player' -Detail ("Waiting for first player. Idle shutdown in {0}." -f (_FormatCountdownShort -DueAt $dueAt)) -SharedState $SharedState -PreserveSince
                _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-waiting-first-player' -Reason 'rehydrated first-player idle window from shared timer state' -Fields @{
                    source = $activity.DetectionSource
                    due = $dueAt
                } -SharedState $SharedState
                $restored++
                continue
            }

            if ($pendingRule -eq 'empty_after_leave' -and $dueAt) {
                Set-ServerRuntimeState -Prefix $prefix -State 'idle_wait' -Detail ("Server empty. Idle shutdown in {0}." -f (_FormatCountdownShort -DueAt $dueAt)) -SharedState $SharedState -PreserveSince
                _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-idle-wait' -Reason 'rehydrated empty-server idle window from shared timer state' -Fields @{
                    source = $activity.DetectionSource
                    due = $dueAt
                } -SharedState $SharedState
                $restored++
                continue
            }

            continue
        }

        if ($dueAt) {
            if ($pendingRule -eq 'signal_wait') {
                $rehydratedState = 'waiting_first_player'
                $rehydratedDetail = _FormatSignalWaitRuntimeDetail -StateCode 'waiting_first_player' -DueAt $dueAt

                $hadSeenPlayers = $false
                try { $hadSeenPlayers = ($null -ne $activity.FirstPlayerSeenAt) } catch { $hadSeenPlayers = $false }
                $becameEmpty = $false
                try { $becameEmpty = ($null -ne $activity.LastBecameEmptyAt) } catch { $becameEmpty = $false }
                if ($hadSeenPlayers -and $becameEmpty) {
                    $rehydratedState = 'idle_wait'
                    $rehydratedDetail = _FormatSignalWaitRuntimeDetail -StateCode 'idle_wait' -DueAt $dueAt
                }

                Set-ServerRuntimeState -Prefix $prefix -State $rehydratedState -Detail $rehydratedDetail -SharedState $SharedState -PreserveSince
                _TraceServerRehydrationDecision -Prefix $prefix -Phase 'restore-runtime' -Action 'restore-signal-wait' -Reason 'rehydrated waiting-for-player-signal state from shared timer state' -Fields @{
                    due = $dueAt
                    hadSeenPlayers = $hadSeenPlayers
                    becameEmpty = $becameEmpty
                    state = $rehydratedState
                } -SharedState $SharedState
                $restored++
            }
        }
    }

    return $restored
}

# -----------------------------------------------------------------------------
#  INTERNAL HELPERS
# -----------------------------------------------------------------------------

function _Log {
    param([string]$Msg, [string]$Level = 'INFO', [switch]$PassThru, [switch]$DebugOnly)
    $gated=$DebugOnly -or $Level -eq 'DEBUG'
    if ($gated -and -not (Test-EccHumanDebugEnabled $script:State.Settings)) {
        if($PassThru){return 'Suppressed'}
        return
    }
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $entry = "[$ts][$Level][ServerManager] $Msg"
    $publication=Write-EccDiagnosticQueue $script:State ServerManager $Msg $Level -DebugOnly:$DebugOnly
    $col = switch ($Level) { 'ERROR'{'Red'} 'WARN'{'Yellow'} default{'Cyan'} }
    # The host is independent of Program admission. Honor a live disable
    # during enqueue without losing the original queue outcome for the caller.
    if (-not $gated -or (Test-EccHumanDebugEnabled $script:State.Settings)) {
        try { Write-Host $entry -ForegroundColor $col } catch {}
    }
    if($PassThru){return $publication}
}

function _LogThrottled {
    param(
        [string]$Key,
        [string]$Msg,
        [string]$Level = 'WARN',
        [int]$WindowSeconds = 30,
        [switch]$DebugOnly
    )

    if ([string]::IsNullOrWhiteSpace($Key)) {
        _Log $Msg -Level $Level -DebugOnly:$DebugOnly
        return
    }

    $shouldLog = $true
    $now = Get-Date
    try {
        if ($script:ErrorThrottle.ContainsKey($Key)) {
            $last = $script:ErrorThrottle[$Key]
            if ($last -is [datetime] -and (($now - $last).TotalSeconds -lt $WindowSeconds)) {
                $shouldLog = $false
            }
        }
        if ($shouldLog) {
            $script:ErrorThrottle[$Key] = $now
        }
    } catch { } # Missing throttle state still permits a single attempt.
    if ($shouldLog) { _Log $Msg -Level $Level -DebugOnly:$DebugOnly }
}

if ($null -eq $script:RuntimeTransitionStats) {
    $script:RuntimeTransitionStats = @{
        ChangedNone = 0
        ChangedDetailOnly = 0
        RealChange = 0
        LastLoggedAt = $null
    }
}

function _ResolveServerRuntimeBadge {
    param([string]$State)

    $normalized = if ([string]::IsNullOrWhiteSpace($State)) { '' } else { $State.Trim().ToLowerInvariant() }
    switch ($normalized) {
        'online'          { return 'ONLINE' }
        'unknown'         { return 'UNKNOWN' }
        'starting'        { return 'STARTING' }
        'stopping'        { return 'STOPPING' }
        'restarting'      { return 'RESTART' }
        'waiting_restart' { return 'WAITING' }
        'waiting_first_player' { return 'WAITING' }
        'blocked'         { return 'BLOCKED' }
        'failed'          { return 'FAILED' }
        'startup_failed'  { return 'FAILED' }
        'stopped'         { return 'STOPPED' }
        'idle_wait'       { return 'IDLE' }
        'idle_shutdown'   { return 'IDLE' }
        default           { return 'OFFLINE' }
    }
}

function _ResolveServerRuntimeLabel {
    param(
        [string]$State,
        [bool]$Running = $false
    )

    $normalized = if ([string]::IsNullOrWhiteSpace($State)) { '' } else { $State.Trim().ToLowerInvariant() }
    switch ($normalized) {
        'online'              { return 'Online' }
        'starting'            { return 'Starting' }
        'stopping'            { return 'Stopping' }
        'restarting'          { return 'Restarting' }
        'waiting_restart'     { return 'Waiting to restart' }
        'waiting_first_player'{ return 'Waiting for first player' }
        'unknown'             { return 'Unknown' }
        'blocked'             { return 'Blocked' }
        'failed'              { return 'Failed' }
        'startup_failed'      { return 'Startup failed' }
        'stopped'             { return 'Stopped' }
        'idle_wait'           { return 'Idle wait' }
        'idle_shutdown'       { return 'Idle shutdown' }
        default               { if ($Running) { return 'Online' } else { return 'Offline' } }
    }
}

function _FormatRelativeAgeShort {
    param(
        [object]$When,
        [string]$EmptyText = 'Never',
        [datetime]$Now = (Get-Date)
    )

    if ($null -eq $When) { return $EmptyText }

    try {
        $stamp = [datetime]$When
    } catch {
        return $EmptyText
    }

    $delta = $Now - $stamp
    if ($delta.TotalSeconds -lt 0) {
        $delta = [timespan]::Zero
    }

    if ($delta.TotalSeconds -lt 10) {
        return 'just now'
    }

    if ($delta.TotalSeconds -lt 60) {
        return ('{0}s ago' -f [Math]::Max(1, [int][Math]::Floor($delta.TotalSeconds)))
    }

    if ($delta.TotalMinutes -lt 60) {
        return ('{0}m ago' -f [Math]::Max(1, [int][Math]::Floor($delta.TotalMinutes)))
    }

    if ($delta.TotalHours -lt 24) {
        $hours = [Math]::Max(1, [int][Math]::Floor($delta.TotalHours))
        $minutes = [Math]::Max(0, [int][Math]::Floor($delta.TotalMinutes % 60))
        if ($minutes -gt 0) {
            return ('{0}h {1}m ago' -f $hours, $minutes)
        }
        return ('{0}h ago' -f $hours)
    }

    $days = [Math]::Max(1, [int][Math]::Floor($delta.TotalDays))
    $remainingHours = [Math]::Max(0, [int][Math]::Floor($delta.TotalHours % 24))
    if ($remainingHours -gt 0) {
        return ('{0}d {1}h ago' -f $days, $remainingHours)
    }
    return ('{0}d ago' -f $days)
}

function _ResolvePlayerObservationSourceLabel {
    param(
        [string]$Source,
        [bool]$Supported = $false,
        [bool]$Available = $false
    )

    $normalized = if ([string]::IsNullOrWhiteSpace($Source)) { '' } else { $Source.Trim().ToLowerInvariant() }
    switch ($normalized) {
        'projectzomboidlog' { return 'PZ player capture' }
        '7daystodietelnet'  { return '7DTD telnet' }
        'hytalewholog'      { return 'Hytale who/log' }
        'palworldrest'      { return 'Palworld REST' }
        'satisfactoryapi'   { return 'Satisfactory API' }
        'satisfactorylog'   { return 'Satisfactory log fallback' }
        'valheimlog'        { return 'Valheim log capture' }
        default {
            if (-not $Supported) { return 'Conservative fallback' }
            if (-not $Available) { return 'Waiting for trusted data' }
            return 'Trusted player data'
        }
    }
}

function Get-ProfileHealthSnapshot {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState = $script:State,
        [bool]$Running = $false
    )
    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) {
        return (ConvertTo-EccProfileHealthView -Running:$Running)
    }
    Initialize-ServerManager -SharedState $SharedState
    $key = $Prefix.ToUpperInvariant()
    $runtime = $null
    $activity = $null
    $runtimeRead='absent';$activityRead='absent'
    try {
        $runtime = Get-ServerRuntimeState -Prefix $key -SharedState $SharedState
        if($null -ne $runtime){$runtimeRead='available'}
    } catch { $runtimeRead='unavailable' }
    try {
        if ($SharedState.PlayerActivityState -and $SharedState.PlayerActivityState.ContainsKey($key)) {
            $activity = $SharedState.PlayerActivityState[$key]
        }
        if($null -ne $activity){$activityRead='available'}
    } catch { $activityRead='unavailable' }
    $view=ConvertTo-EccProfileHealthView -Runtime $runtime -Activity $activity -Running:$Running
    $view['RuntimeRead']=$runtimeRead
    $view['ActivityRead']=$activityRead
    if(($runtimeRead -eq 'unavailable' -or $activityRead -eq 'unavailable') -and $view.HealthCode -eq 'healthy'){
        $view.HealthCode='waiting'
        $view.HealthText='Waiting for data'
        $view.Summary='Some profile health inputs could not be read.'
    }
    return $view
}

function ConvertTo-EccProfileHealthView {
    param(
        [object]$Runtime,
        [object]$Activity,
        [bool]$Running = $false,
        [datetime]$Now = (Get-Date)
    )

    $result = [ordered]@{
        HealthCode         = 'healthy'
        HealthText         = if ($Running) { 'Healthy' } else { 'Ready' }
        Summary            = if ($Running) { 'Server is running cleanly.' } else { 'Profile is ready.' }
        PlayerSource       = 'Conservative fallback'
        PlayerSourceCode   = ''
        DetectionSupported = $false
        DetectionAvailable = $false
        SourceNote         = ''
        LastEventLabel     = if ($Running) { 'Online' } else { 'Offline' }
        LastEventText      = if ($Running) { 'Server is running.' } else { 'Server is offline.' }
        LastEventAt        = $null
        LastEventAge       = 'unknown'
        LastPlayerSeen     = 'Never'
        LastPlayerSeenAt   = $null
        ConservativeMode   = $false
        ConservativeNote   = ''
        CurrentCount       = 0
    }

    $runtimeCode = ''
    $runtimeDetail = ''
    $runtimeSince = $null
    try {
        $runtime = $Runtime
        if ($runtime) {
            try { $runtimeCode = [string]$runtime.Code } catch { $runtimeCode = '' }
            try { $runtimeDetail = [string]$runtime.Detail } catch { $runtimeDetail = '' }
            try { $runtimeSince = [datetime]$runtime.Since } catch { $runtimeSince = $null }
        }
    } catch { }

    $activity = $Activity

    $detectionSupported = $false
    $detectionAvailable = $false
    $detectionSource = ''
    $sourceNote = ''
    $currentCount = 0
    $lastObservedAt = $null
    $lastNonZeroAt = $null

    if ($activity) {
        try { $detectionSupported = [bool]$activity.DetectionSupported } catch { $detectionSupported = $false }
        try { $detectionAvailable = [bool]$activity.DetectionAvailable } catch { $detectionAvailable = $false }
        try { $detectionSource = [string]$activity.DetectionSource } catch { $detectionSource = '' }
        try { $sourceNote = [string]$activity.Note } catch { $sourceNote = '' }
        try { $currentCount = [Math]::Max(0, [int]$activity.CurrentCount) } catch { $currentCount = 0 }
        try { $lastObservedAt = [datetime]$activity.LastObservedAt } catch { $lastObservedAt = $null }
        try { $lastNonZeroAt = [datetime]$activity.LastNonZeroAt } catch { $lastNonZeroAt = $null }
    }

    $result.PlayerSource = _ResolvePlayerObservationSourceLabel -Source $detectionSource -Supported:$detectionSupported -Available:$detectionAvailable
    $result.PlayerSourceCode = $detectionSource
    $result.DetectionSupported = $detectionSupported
    $result.DetectionAvailable = $detectionAvailable
    $result.SourceNote = $sourceNote
    $result.CurrentCount = $currentCount

    $lastPlayerSeenAt = $null
    if ($currentCount -gt 0 -and $lastObservedAt) {
        $lastPlayerSeenAt = $lastObservedAt
        $result.LastPlayerSeen = 'Active now'
    } elseif ($lastNonZeroAt) {
        $lastPlayerSeenAt = $lastNonZeroAt
        $result.LastPlayerSeen = (_FormatRelativeAgeShort -When $lastNonZeroAt -EmptyText 'Never' -Now $Now)
    }
    $result.LastPlayerSeenAt = $lastPlayerSeenAt

    $eventLabel = _ResolveServerRuntimeLabel -State $runtimeCode -Running:$Running
    $eventText = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) { $runtimeDetail } else { $eventLabel }
    $result.LastEventLabel = $eventLabel
    $result.LastEventText = $eventText
    $result.LastEventAt = $runtimeSince
    $result.LastEventAge = (_FormatRelativeAgeShort -When $runtimeSince -EmptyText 'unknown' -Now $Now)

    $normalizedRuntimeCode = if ([string]::IsNullOrWhiteSpace($runtimeCode)) { '' } else { $runtimeCode.Trim().ToLowerInvariant() }
    $conservativeMode = ($Running -and (-not $detectionSupported))
    $result.ConservativeMode = $conservativeMode
    if ($conservativeMode) {
        $result.ConservativeNote = if (-not [string]::IsNullOrWhiteSpace($sourceNote)) {
            $sourceNote
        } else {
            'Trusted player detection is not available yet. Idle shutdown stays conservative.'
        }
    }

    switch ($normalizedRuntimeCode) {
        'failed' {
            $result.HealthCode = 'error'
            $result.HealthText = 'Error'
            $result.Summary = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) { $runtimeDetail } else { 'Server is in a failed state.' }
            return $result
        }
        'startup_failed' {
            $result.HealthCode = 'error'
            $result.HealthText = 'Error'
            $result.Summary = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) { $runtimeDetail } else { 'Startup failed before the server became ready.' }
            return $result
        }
        'blocked' {
            $result.HealthCode = 'error'
            $result.HealthText = 'Error'
            $result.Summary = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) { $runtimeDetail } else { 'ECC blocked this launch until the issue is resolved.' }
            return $result
        }
    }

    if ($Running -and $detectionSupported -and (-not $detectionAvailable)) {
        $result.HealthCode = 'waiting'
        $result.HealthText = 'Waiting for data'
        $result.Summary = if (-not [string]::IsNullOrWhiteSpace($sourceNote)) {
            $sourceNote
        } else {
            'Waiting for trusted player data.'
        }
        return $result
    }

    if ($normalizedRuntimeCode -in @('waiting_restart','idle_shutdown','restarting','stopping')) {
        $result.HealthCode = 'warning'
        $result.HealthText = 'Warning'
        $result.Summary = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) {
            $runtimeDetail
        } else {
            'Server needs attention before it returns to a steady state.'
        }
        return $result
    }

    if ($Running -and -not $detectionSupported) {
        $result.HealthCode = 'warning'
        $result.HealthText = 'Warning'
        $result.Summary = if (-not [string]::IsNullOrWhiteSpace($sourceNote)) {
            $sourceNote
        } else {
            'Trusted player detection is not available yet. Idle shutdown stays conservative.'
        }
        return $result
    }

    if ($normalizedRuntimeCode -eq 'starting') {
        $result.HealthCode = 'waiting'
        $result.HealthText = 'Waiting for data'
        $result.Summary = if (-not [string]::IsNullOrWhiteSpace($runtimeDetail)) {
            $runtimeDetail
        } else {
            'Server startup is still in progress.'
        }
        return $result
    }

    if ($Running -and $detectionSupported -and $detectionAvailable) {
        $result.Summary = if ($currentCount -gt 0) {
            'Trusted player data is live.'
        } else {
            'Trusted player data is current and the server is empty.'
        }
    } elseif ($Running) {
        $result.HealthText = 'Healthy'
        $result.Summary = 'Server is running cleanly.'
    } else {
        $result.HealthText = 'Ready'
        $result.Summary = 'Profile is ready.'
    }

    return $result
}

function _GetRuntimeTransitionGameName {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    $key = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($key)) { return '' }

    try {
        if ($SharedState -and $SharedState.ContainsKey('Profiles') -and $SharedState.Profiles) {
            if ($SharedState.Profiles.ContainsKey($key)) {
                $profile = $SharedState.Profiles[$key]
                if ($profile -and -not [string]::IsNullOrWhiteSpace([string]$profile.GameName)) {
                    return [string]$profile.GameName
                }
            } elseif ($SharedState.Profiles.ContainsKey($Prefix)) {
                $profile = $SharedState.Profiles[$Prefix]
                if ($profile -and -not [string]::IsNullOrWhiteSpace([string]$profile.GameName)) {
                    return [string]$profile.GameName
                }
            }
        }
    } catch { }

    return $key
}

function _FormatRuntimeTransitionText {
    param(
        [object]$Value,
        [int]$MaxLength = 140
    )

    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    if ([string]::IsNullOrWhiteSpace($text)) { return '""' }

    $text = $text -replace "(`r`n|`n|`r)", ' '
    $text = $text -replace '\s+', ' '
    $text = $text.Trim()
    if ($text.Length -gt $MaxLength) {
        $text = $text.Substring(0, $MaxLength) + '...'
    }
    $text = $text.Replace('"', "'")
    return '"' + $text + '"'
}

function _NormalizeRuntimeTransitionToken {
    param(
        [object]$Value,
        [string]$Default = '<none>'
    )

    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    if ([string]::IsNullOrWhiteSpace($text)) { return $Default }
    return $text.Trim()
}

function _TraceServerRuntimeStateTransition {
    param(
        [string]$Prefix,
        [object]$OldEntry,
        [object]$NewEntry,
        [hashtable]$SharedState = $script:State,
        [string]$Action = 'set',
        [switch]$PreserveSince
    )

    $key = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($key)) { return }

    $oldCodeRaw = $null
    $oldBadgeRaw = $null
    $oldLevelRaw = $null
    $oldDetail = $null
    $newCodeRaw = $null
    $newBadgeRaw = $null
    $newLevelRaw = $null
    $newDetail = $null

    try { $oldCodeRaw = $OldEntry.Code } catch { $oldCodeRaw = $null }
    try { $oldBadgeRaw = $OldEntry.Badge } catch { $oldBadgeRaw = $null }
    try { $oldLevelRaw = $OldEntry.Level } catch { $oldLevelRaw = $null }
    try { $oldDetail = $OldEntry.Detail } catch { $oldDetail = $null }

    try { $newCodeRaw = $NewEntry.Code } catch { $newCodeRaw = $null }
    try { $newBadgeRaw = $NewEntry.Badge } catch { $newBadgeRaw = $null }
    try { $newLevelRaw = $NewEntry.Level } catch { $newLevelRaw = $null }
    try { $newDetail = $NewEntry.Detail } catch { $newDetail = $null }

    $oldCode   = _NormalizeRuntimeTransitionToken $oldCodeRaw
    $oldBadge  = _NormalizeRuntimeTransitionToken $oldBadgeRaw
    $oldLevel  = _NormalizeRuntimeTransitionToken $oldLevelRaw

    $newCode   = _NormalizeRuntimeTransitionToken $newCodeRaw
    $newBadge  = _NormalizeRuntimeTransitionToken $newBadgeRaw
    $newLevel  = _NormalizeRuntimeTransitionToken $newLevelRaw

    if ($Action -eq 'set') {
        $oldSince = $null
        $newSince = $null
        try { $oldSince = [datetime]$OldEntry.Since } catch { $oldSince = $null }
        try { $newSince = [datetime]$NewEntry.Since } catch { $newSince = $null }
        $noStateChange =
            ($oldCode -eq $newCode) -and
            ($oldBadge -eq $newBadge) -and
            ($oldLevel -eq $newLevel) -and
            ([string]$oldDetail -eq [string]$newDetail)
        $sameSince = ($null -eq $oldSince -and $null -eq $newSince) -or ($oldSince -eq $newSince)
        if ($noStateChange -and $sameSince) { return }
    } elseif ($Action -eq 'clear' -and $null -eq $OldEntry) {
        return
    }

    $changed = New-Object System.Collections.Generic.List[string]
    if ($oldCode -ne $newCode) { $changed.Add('code') | Out-Null }
    if ($oldBadge -ne $newBadge) { $changed.Add('badge') | Out-Null }
    if ($oldLevel -ne $newLevel) { $changed.Add('level') | Out-Null }
    if ([string]$oldDetail -ne [string]$newDetail) { $changed.Add('detail') | Out-Null }
    if ($PreserveSince) { $changed.Add('preserve-since') | Out-Null }

    $changeSummary = if ($changed.Count -gt 0) { $changed -join ',' } else { 'none' }
    $gameName = _GetRuntimeTransitionGameName -Prefix $key -SharedState $SharedState
    $transitionBucket = 'RealChange'
    if ($changeSummary -eq 'none') {
        $transitionBucket = 'ChangedNone'
    } elseif ($changed.Count -eq 1 -and $changed[0] -eq 'detail') {
        $transitionBucket = 'ChangedDetailOnly'
    }

    try {
        if (-not $script:RuntimeTransitionStats) {
            $script:RuntimeTransitionStats = @{
                ChangedNone = 0
                ChangedDetailOnly = 0
                RealChange = 0
                LastLoggedAt = $null
            }
        }
        $script:RuntimeTransitionStats[$transitionBucket] = [int]$script:RuntimeTransitionStats[$transitionBucket] + 1
        $statsNow = Get-Date
        $lastLoggedAt = $null
        try { $lastLoggedAt = $script:RuntimeTransitionStats.LastLoggedAt } catch { $lastLoggedAt = $null }
        if (-not ($lastLoggedAt -is [datetime]) -or (($statsNow - $lastLoggedAt).TotalSeconds -ge 30)) {
            $script:RuntimeTransitionStats.LastLoggedAt = $statsNow
            _Log ('STATECOUNTS none={0} detailOnly={1} real={2}' -f `
                $script:RuntimeTransitionStats.ChangedNone, `
                $script:RuntimeTransitionStats.ChangedDetailOnly, `
                $script:RuntimeTransitionStats.RealChange) -Level DEBUG
        }
    } catch { }

    $message =
        'ECC is describing a runtime state transition on the caller thread; game readiness is separate. STATE transition ' +
        'prefix=' + $key + ' ' +
        'game=' + (_FormatRuntimeTransitionText -Value $gameName) + ' ' +
        'action=' + (_NormalizeRuntimeTransitionToken -Value $Action -Default 'set') + ' ' +
        'bucket=' + $transitionBucket + ' ' +
        'changed=' + $changeSummary + ' ' +
        'from.code=' + $oldCode + ' ' +
        'to.code=' + $newCode + ' ' +
        'from.badge=' + $oldBadge + ' ' +
        'to.badge=' + $newBadge + ' ' +
        'from.level=' + $oldLevel + ' ' +
        'to.level=' + $newLevel + ' ' +
        'from.detail=' + (_FormatRuntimeTransitionText -Value $oldDetail) + ' ' +
        'to.detail=' + (_FormatRuntimeTransitionText -Value $newDetail)

    _Log $message -Level DEBUG
}

function _FormatTimerTransitionTime {
    param(
        [object]$Value,
        [string]$Default = '<none>'
    )

    if ($null -eq $Value) { return $Default }
    try {
        return ([datetime]$Value).ToString('o')
    } catch {
        return $Default
    }
}

function _TraceServerTimerDecision {
    param(
        [string]$Prefix,
        [string]$Timer,
        [object]$OldRule,
        [object]$OldDueAt,
        [object]$NewRule,
        [object]$NewDueAt,
        [string]$Reason = '',
        [hashtable]$SharedState = $script:State,
        [string]$Action = ''
    )

    $key = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($key)) { return }

    $timerName = _NormalizeRuntimeTransitionToken -Value $Timer -Default 'unknown'
    $oldRuleToken = _NormalizeRuntimeTransitionToken -Value $OldRule
    $newRuleToken = _NormalizeRuntimeTransitionToken -Value $NewRule
    $oldDueToken = _FormatTimerTransitionTime -Value $OldDueAt
    $newDueToken = _FormatTimerTransitionTime -Value $NewDueAt

    $rulesChanged = $oldRuleToken -ne $newRuleToken
    $dueChanged = $oldDueToken -ne $newDueToken
    if ([string]::IsNullOrWhiteSpace($Action)) {
        if (($oldRuleToken -eq '<none>') -and ($newRuleToken -ne '<none>')) {
            $Action = 'arm'
        } elseif (($oldRuleToken -ne '<none>') -and ($newRuleToken -eq '<none>')) {
            $Action = 'disarm'
        } elseif ($rulesChanged -or $dueChanged) {
            $Action = 'rearm'
        } else {
            return
        }
    }

    $gameName = _GetRuntimeTransitionGameName -Prefix $key -SharedState $SharedState
    $message =
        'TIMER decision ' +
        'prefix=' + $key + ' ' +
        'game=' + (_FormatRuntimeTransitionText -Value $gameName) + ' ' +
        'timer=' + $timerName + ' ' +
        'action=' + (_NormalizeRuntimeTransitionToken -Value $Action -Default 'observe') + ' ' +
        'from.rule=' + $oldRuleToken + ' ' +
        'to.rule=' + $newRuleToken + ' ' +
        'from.due=' + $oldDueToken + ' ' +
        'to.due=' + $newDueToken + ' ' +
        'reason=' + (_FormatRuntimeTransitionText -Value $Reason)

    _Log $message -Level DEBUG
}

function _TracePlayerObservationDecision {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [object]$Snapshot,
        [hashtable]$SharedState = $script:State
    )

    $health=$null;$attemptTick=0L;$publication='not_attempted';$claimed=$false;$deferredAtAttempt=0L
    try{
    $key = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($key) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState
    # Only successfully queued current decisions enter this diagnostic dedup map.
    # Clear while disabled so re-enabling describes the current observation once;
    # this never acquires a player count or replays a game command.
    if(-not (Test-EccHumanDebugEnabled $SharedState.Settings)){$SharedState.PlayerObservationTrace.Remove($key);$SharedState.PlayerObservationPublication.Remove($key);return}

    # This is diagnostic retry state, not a player-query schedule. Queue failure
    # must not advance the admitted signature, but retrying every monitor visit
    # would repeat the same console detail. Retain scalar facts only; this map
    # is pruned with the existing session caches and reset on observed Debug off.
    $publicationMap=$SharedState.PlayerObservationPublication
    [Threading.Monitor]::Enter($publicationMap.SyncRoot)
    try{
        if($publicationMap[$key] -isnot [hashtable]){
            $publicationMap[$key]=[hashtable]::Synchronized(@{Attempts=0L;Failures=0L;DeferredVisits=0L;NextRetryTick=0L;LastOutcome='';LastAttemptUtc=$null;LastThreadId=0;LastAttemptElapsedMs=$null;InFlight=$false})
        }
        $health=$publicationMap[$key]
    }finally{[Threading.Monitor]::Exit($publicationMap.SyncRoot)}
    # Snapshot callers can share this profile. Claim only scalar bookkeeping;
    # release the gate before private formatting, queue/console or REC callbacks.
    [Threading.Monitor]::Enter($health.SyncRoot)
    try{
        if($health.InFlight -or ($health.NextRetryTick -gt 0 -and [Diagnostics.Stopwatch]::GetTimestamp() -lt $health.NextRetryTick)){$health.DeferredVisits++;return}
        $health.InFlight=$true;$claimed=$true;$deferredAtAttempt=$health.DeferredVisits;$health.DeferredVisits=0L
    }finally{[Threading.Monitor]::Exit($health.SyncRoot)}

    $supported = if ($Snapshot -and $Snapshot.Supported) { 'true' } else { 'false' }
    $available = if ($Snapshot -and $Snapshot.Available) { 'true' } else { 'false' }
    $source = _NormalizeRuntimeTransitionToken $(if ($Snapshot) { $Snapshot.Source } else { $null })
    $note = if ($Snapshot) { $Snapshot.Note } else { '' }
    $count = 'unknown'
    if($Snapshot.Available -and $null -ne $Snapshot.Count){$count=$Snapshot.Count}

    $signature = [ordered]@{
        Supported = $supported
        Available = $available
        Source    = $source
        Note      = [string]$note
    }

    $previous = $null
    try {
        if ($SharedState.PlayerObservationTrace.ContainsKey($key)) {
            $previous = $SharedState.PlayerObservationTrace[$key]
        }
    } catch { $previous = $null }

    $sameDecision = $false
    if ($previous) {
        $sameDecision =
            ("$($previous.Supported)" -eq $supported) -and
            ("$($previous.Available)" -eq $available) -and
            ("$($previous.Source)" -eq $source) -and
            ("$($previous.Note)" -eq [string]$note)
    }
    if ($sameDecision) { return }

    $attemptTick=[Diagnostics.Stopwatch]::GetTimestamp();$health.Attempts++;$health.LastAttemptUtc=[datetime]::UtcNow;$health.LastThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId
    $gameName = _GetRuntimeTransitionGameName -Prefix $key -SharedState $SharedState
    $message =
        'ECC selected the current player observation source; this diagnostic does not acquire a fresh count. PLAYER source ' +
        'prefix=' + $key + ' ' +
        'game=' + (_FormatRuntimeTransitionText -Value $gameName) + ' ' +
        'supported=' + $supported + ' ' +
        'available=' + $available + ' ' +
        'source=' + $source + ' ' +
        'count=' + $count + ' ' +
        'note=' + (_FormatRuntimeTransitionText -Value $note) +
        ('; caller thread {0}; diagnostic visits deferred since the last attempt={1}. Queue return is admission, not display or persistence; a throwing sink may already have accepted data.' -f $health.LastThreadId,$deferredAtAttempt)

    $publication=_Log $message -Level DEBUG -PassThru;$health.LastOutcome=$publication
    if($publication -eq 'Queued'){
        # A sink can retire this row through cleanup or observed Debug-off.
        # Leave its signature absent if the row is no longer current here;
        # full concurrent session/generation reconciliation remains caller-owned.
        if([object]::ReferenceEquals($publicationMap[$key],$health)){$SharedState.PlayerObservationTrace[$key]=$signature}
        $health.NextRetryTick=0L
    }else{
        $health.Failures++
        $health.NextRetryTick=[Diagnostics.Stopwatch]::GetTimestamp()+[long](30*[Diagnostics.Stopwatch]::Frequency)
    }
    }catch{
        if($health){
            # Preserve a known queue acknowledgement if later dedup bookkeeping
            # failed. A bounded retry is not a claim that the prior line was lost.
            $health.LastOutcome=if($publication -eq 'Queued'){'Queued'}else{'Failed'}
            $health.Failures++;$health.NextRetryTick=[Diagnostics.Stopwatch]::GetTimestamp()+[long](30*[Diagnostics.Stopwatch]::Frequency)
        }
        if($publication -ne 'Queued'){Set-EccDiagnosticPublication $SharedState ServerManager Failed}
    }finally{
        if($claimed -and $health){
            if($attemptTick -gt 0){$health.LastAttemptElapsedMs=([Diagnostics.Stopwatch]::GetTimestamp()-$attemptTick)*1000.0/[Diagnostics.Stopwatch]::Frequency}
            $health.InFlight=$false
        }
    }
}

function _FormatRehydrationTraceValue {
    param(
        [object]$Value
    )

    if ($Value -is [datetime]) {
        return (_FormatTimerTransitionTime -Value $Value)
    }

    if ($Value -is [bool]) {
        return $(if ([bool]$Value) { 'true' } else { 'false' })
    }

    if ($null -eq $Value) { return '<none>' }

    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) { return '<none>' }

    if ($text -match '^[A-Za-z0-9_.:/-]+$') {
        return $text.Trim()
    }

    return (_FormatRuntimeTransitionText -Value $text)
}

function _TraceServerRehydrationDecision {
    param(
        [string]$Prefix,
        [string]$Phase,
        [string]$Action,
        [string]$Reason = '',
        [hashtable]$Fields = $null,
        [hashtable]$SharedState = $script:State
    )

    $key = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($key)) { return }

    $gameName = _GetRuntimeTransitionGameName -Prefix $key -SharedState $SharedState
    $parts = New-Object 'System.Collections.Generic.List[string]'
    $parts.Add('REHYDRATE decision') | Out-Null
    $parts.Add('prefix=' + $key) | Out-Null
    $parts.Add('game=' + (_FormatRuntimeTransitionText -Value $gameName)) | Out-Null
    $parts.Add('phase=' + (_NormalizeRuntimeTransitionToken -Value $Phase -Default 'unknown')) | Out-Null
    $parts.Add('action=' + (_NormalizeRuntimeTransitionToken -Value $Action -Default 'observe')) | Out-Null

    if ($Fields) {
        foreach ($fieldKey in @($Fields.Keys)) {
            $parts.Add(($fieldKey + '=' + (_FormatRehydrationTraceValue -Value $Fields[$fieldKey]))) | Out-Null
        }
    }

    $parts.Add('reason=' + (_FormatRuntimeTransitionText -Value $Reason)) | Out-Null
    _Log ($parts -join ' ') -Level DEBUG
}

function _TraceDiscordSendDecision {
    param(
        [string]$Prefix = '',
        [object]$Profile = $null,
        [string]$Event = '',
        [string]$Tag = '',
        [string]$Action = '',
        [string]$Reason = '',
        [string]$Message = '',
        [hashtable]$SharedState = $script:State
    )

    $prefixKey = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.Trim().ToUpperInvariant() }
    $gameName = ''
    if (-not [string]::IsNullOrWhiteSpace($prefixKey)) {
        $gameName = _GetRuntimeTransitionGameName -Prefix $prefixKey -SharedState $SharedState
    } elseif ($Profile -and -not [string]::IsNullOrWhiteSpace([string]$Profile.GameName)) {
        $gameName = [string]$Profile.GameName
    } else {
        $gameName = 'ECC'
    }

    $parts = New-Object 'System.Collections.Generic.List[string]'
    $parts.Add('DISCORD decision') | Out-Null
    if (-not [string]::IsNullOrWhiteSpace($prefixKey)) {
        $parts.Add('prefix=' + $prefixKey) | Out-Null
    }
    $parts.Add('game=' + (_FormatRuntimeTransitionText -Value $gameName)) | Out-Null
    $parts.Add('event=' + (_NormalizeRuntimeTransitionToken -Value $Event -Default '<generic>')) | Out-Null
    $parts.Add('tag=' + (_NormalizeRuntimeTransitionToken -Value $Tag)) | Out-Null
    $parts.Add('action=' + (_NormalizeRuntimeTransitionToken -Value $Action -Default 'observe')) | Out-Null
    if (-not [string]::IsNullOrWhiteSpace($Message)) {
        $parts.Add('preview=' + (_FormatRuntimeTransitionText -Value $Message)) | Out-Null
    }
    $parts.Add('reason=' + (_FormatRuntimeTransitionText -Value $Reason)) | Out-Null
    _Log ($parts -join ' ') -Level DEBUG
}

function _LogProfileError {
    param(
        [string]$Prefix = '',
        [object]$Profile = $null,
        [string]$Message = '',
        [object]$ErrorRecord = $null,
        [string]$Action = '',
        [string]$Module = 'ServerManager',
        [string]$Function = '',
        [string]$Fallback = '',
        [string]$Recovery = '',
        [string]$Level = 'ERROR',
        [hashtable]$SharedState = $script:State,
        [switch]$CategoryOnly
    )

    $prefixKey = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.Trim().ToUpperInvariant() }
    $gameName = ''
    if ($Profile -and -not [string]::IsNullOrWhiteSpace([string]$Profile.GameName)) {
        $gameName = [string]$Profile.GameName
    } elseif (-not [string]::IsNullOrWhiteSpace($prefixKey)) {
        $gameName = _GetRuntimeTransitionGameName -Prefix $prefixKey -SharedState $SharedState
    } else {
        $gameName = 'Unknown'
    }

    $parts = New-Object 'System.Collections.Generic.List[string]'
    $parts.Add('ERROR context') | Out-Null
    if (-not [string]::IsNullOrWhiteSpace($prefixKey)) {
        $parts.Add('prefix=' + $prefixKey) | Out-Null
    }
    $parts.Add('game=' + (_FormatRuntimeTransitionText -Value $gameName)) | Out-Null

    if (-not [string]::IsNullOrWhiteSpace($Action)) {
        $parts.Add('action=' + (_NormalizeRuntimeTransitionToken -Value $Action -Default '<none>')) | Out-Null
    }
    if (-not [string]::IsNullOrWhiteSpace($Module)) {
        $parts.Add('module=' + (_NormalizeRuntimeTransitionToken -Value $Module -Default '<none>')) | Out-Null
    }
    if (-not [string]::IsNullOrWhiteSpace($Function)) {
        $parts.Add('function=' + (_NormalizeRuntimeTransitionToken -Value $Function -Default '<none>')) | Out-Null
    }
    if (-not [string]::IsNullOrWhiteSpace($Message)) {
        $parts.Add('message=' + (_FormatRuntimeTransitionText -Value $Message)) | Out-Null
    }
    if ($CategoryOnly -and $ErrorRecord -is [Management.Automation.ErrorRecord]) {
        $parts.Add('errorCategory=' + $ErrorRecord.CategoryInfo.Category) | Out-Null
    } elseif (-not $CategoryOnly -and $null -ne $ErrorRecord) {
        $exceptionText = ''
        try { $exceptionText = $ErrorRecord.Exception.Message } catch { $exceptionText = '' }
        if ([string]::IsNullOrWhiteSpace($exceptionText)) {
            try { $exceptionText = [string]$ErrorRecord } catch { $exceptionText = '' }
        }
        if (-not [string]::IsNullOrWhiteSpace($exceptionText)) {
            $parts.Add('exception=' + (_FormatRuntimeTransitionText -Value $exceptionText)) | Out-Null
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($Fallback)) {
        $parts.Add('fallback=' + (_FormatRuntimeTransitionText -Value $Fallback)) | Out-Null
    }
    if (-not [string]::IsNullOrWhiteSpace($Recovery)) {
        $parts.Add('recovery=' + (_FormatRuntimeTransitionText -Value $Recovery)) | Out-Null
    }

    _Log ($parts -join ' ') -Level $Level
}

function Set-ServerRuntimeState {
    param(
        [string]$Prefix,
        [string]$State,
        [string]$Detail = '',
        [string]$Badge = '',
        [string]$Level = 'INFO',
        [hashtable]$SharedState = $script:State,
        [switch]$PreserveSince
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $existing = $null
    if ($SharedState.ServerRuntimeState.ContainsKey($key)) {
        $existing = $SharedState.ServerRuntimeState[$key]
    }

    $since = Get-Date
    if ($PreserveSince -and $existing -and $existing.Since) {
        try { $since = [datetime]$existing.Since } catch { $since = Get-Date }
    }

    if ([string]::IsNullOrWhiteSpace($Badge)) {
        $Badge = _ResolveServerRuntimeBadge -State $State
    }

    $newEntry = [ordered]@{
        Code   = if ([string]::IsNullOrWhiteSpace($State)) { 'offline' } else { $State }
        Badge  = $Badge
        Detail = [string]$Detail
        Level  = if ([string]::IsNullOrWhiteSpace($Level)) { 'INFO' } else { $Level.ToUpperInvariant() }
        Since  = $since
    }
    try{if($SharedState.ReadinessHealth -and $SharedState.ReadinessHealth[$key].Latest){$newEntry['ReadinessEvidence']=$SharedState.ReadinessHealth[$key].Latest.Clone()}}catch{}
    $SharedState.ServerRuntimeState[$key] = $newEntry

    # State is committed on the owning caller thread. A diagnostic formatter or
    # queue failure cannot roll it back and must not invite a second game action.
    try{_TraceServerRuntimeStateTransition -Prefix $key -OldEntry $existing -NewEntry $newEntry -SharedState $SharedState -Action 'set' -PreserveSince:$PreserveSince}
    catch{Set-EccDiagnosticPublication $SharedState ServerManager Failed}
}

function Get-ServerRuntimeState {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState -or -not $SharedState.ContainsKey('ServerRuntimeState')) {
        return $null
    }

    $key = $Prefix.ToUpperInvariant()
    if ($SharedState.ServerRuntimeState.ContainsKey($key)) {
        $runtime=$SharedState.ServerRuntimeState[$key]
        if($runtime.Code -eq 'online' -and $SharedState.Profiles){
            $game=$SharedState.Profiles[$key].KnownGame
            if(($game -eq 'Hytale' -and !(Test-EccHytaleJoinable $SharedState $key)) -or
               ($game -eq 'Palworld' -and !(_TestPalworldRosterReady $SharedState $key))){
                return [ordered]@{Code='unknown';Badge='UNKNOWN';Level='WARN';Since=$runtime.Since
                    Detail='Readiness is unconfirmed. Check the current login and player connection.'}
            }
        }
        return $runtime
    }

    return $null
}

function Clear-ServerRuntimeState {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State,
        [string[]]$OnlyIfState
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState -or -not $SharedState.ContainsKey('ServerRuntimeState')) {
        return
    }

    $key = $Prefix.ToUpperInvariant()
    $states = $SharedState.ServerRuntimeState
    [Threading.Monitor]::Enter($states.SyncRoot)
    try {
        if (-not $states.ContainsKey($key)) { return }
        $existing = $states[$key]
        if ($OnlyIfState -and $existing.Code -notin $OnlyIfState) { return }
        $states.Remove($key)
    } finally { [Threading.Monitor]::Exit($states.SyncRoot) }
    # Removal is already committed; publication has its own bounded health.
    try{_TraceServerRuntimeStateTransition -Prefix $key -OldEntry $existing -NewEntry $null -SharedState $SharedState -Action 'clear'}
    catch{Set-EccDiagnosticPublication $SharedState ServerManager Failed}
}

function Assert-EccDesktopFikaOwner($state,$key) {
    $binding=if($state.PriorityLaunchJobs){$state.PriorityLaunchJobs[$key+':Fika']}
    $manager=if($state.FikaHeadlessManagers){$state.FikaHeadlessManagers[$key]}
    # Priority tracking can retire its root row during shutdown. Keep the
    # original Fika registration on the job, even after its manager exits.
    if(!$binding){
        if(!$manager -or !$state.DesktopTrackLaunch){return}
    }elseif($binding.Owner -is [Ecc.PriorityLaunchJob] -and !$binding.Owner.IsDisposed -and
        $binding.Pid -eq $binding.Owner.RootProcess.Id -and $binding.StartedUtc -eq $binding.Owner.RootStartedUtc -and
        (!$manager -or ($manager.Pid -eq $binding.Pid -and [object]::ReferenceEquals($manager.Process,$binding.Owner.RootProcess))) -and
        $binding.Generation -and $binding.FikaIdentity.Prefix -eq $key -and
        $binding.FikaIdentity.Launch -ceq $binding.Generation -and $binding.FikaIdentity.Owner -ceq $binding.Owner.Generation -and
        ![object]::ReferenceEquals($binding.Owner,$state.PriorityLaunchJobs[$key+':Server'].Owner)){
        return
    }
    throw [IO.InvalidDataException]::new('Fika ownership could not be confirmed. Check the manager and headless clients before retrying.')
}

function _GetFikaLifecycleGate {
    param([hashtable]$SharedState)
    [Threading.Monitor]::Enter($SharedState.SyncRoot)
    try{
        if(-not $SharedState.FikaLifecycleGate){$SharedState.FikaLifecycleGate=[object]::new()}
        return $SharedState.FikaLifecycleGate
    }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
}
function Start-FikaHeadlessManager {
    param(
        [string]$Prefix,
        [object]$Profile,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $Profile -or -not $SharedState) { return $false }
    if (-not (_TestProfileGame -Profile $Profile -KnownGame 'SPT')) { return $false }
    if ($Profile.EnableFikaHeadlessManager -isnot [bool] -or !$Profile.EnableFikaHeadlessManager -or
        $Profile.FikaAutoEnableSuppressed -or $Profile.Prefix -ne $Prefix) { return $false }

    Initialize-ServerManager -SharedState $SharedState
    $fikaGate=_GetFikaLifecycleGate $SharedState
    [Threading.Monitor]::Enter($fikaGate)
    try {
    if($SharedState.AppClosing) { throw 'ECC is shutting down; Fika launches are blocked.' }
    $key = $Prefix.ToUpperInvariant()
    Assert-EccNoFailedPriorityLaunch $SharedState $key Fika
    Assert-EccDesktopFikaOwner $SharedState $key
    # The job can still own children after the manager entry has disappeared.
    $jobBinding=if($SharedState.PriorityLaunchJobs){$SharedState.PriorityLaunchJobs[$key+':Fika']}else{$null}
    if($jobBinding){
        if(@($jobBinding.Owner.Snapshot()).Count){
            $selected=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
            if($jobBinding.FikaIdentity.Path -ne [IO.Path]::Combine($selected,'FikaHeadlessManager.exe')){
                throw [IO.InvalidDataException]::new('The selected SPT folder changed. Stop the previous Fika job before starting another.')
            }
            return $true
        }
        Stop-EccPriorityLaunchJob $SharedState $key Fika
    }
    if ($SharedState.FikaHeadlessManagers.ContainsKey($key)) {
        $existing = $SharedState.FikaHeadlessManagers[$key]
        if(-not $jobBinding){
            # Retain launch identity: a PID lookup after wrapper exit can find an unrelated reuse.
            try { if($existing.Process -and -not $existing.Process.HasExited){return $true} } catch { }
        }
        try { $SharedState.FikaHeadlessManagers.Remove($key) } catch { }
    }

    $root = [Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
    if ([string]::IsNullOrWhiteSpace($root)) {
        _Log "[$($Profile.GameName)] Fika Headless Manager was enabled, but the SPT root folder is empty." -Level WARN
        return $false
    }

    $root=[IO.Path]::GetFullPath($root)
    $managerPath = Join-Path $root 'FikaHeadlessManager.exe'
    if (-not (Test-Path -LiteralPath $managerPath -PathType Leaf) -or
        ([IO.File]::GetAttributes($managerPath) -band [IO.FileAttributes]::ReparsePoint)) {
        _Log "[$($Profile.GameName)] Check FikaHeadlessManager.exe in the selected SPT folder." -Level WARN
        return $false
    }
    # A second profile for the same installation must not start another
    # manager while a headless client survives its original parent.
    [Threading.Monitor]::Enter($SharedState.PriorityLaunchJobs.SyncRoot)
    try{$activeJobs=@($SharedState.PriorityLaunchJobs.Keys)}finally{[Threading.Monitor]::Exit($SharedState.PriorityLaunchJobs.SyncRoot)}
    foreach($other in $activeJobs){
        if($other -notlike '*:Fika'){continue}
        $tracked=$SharedState.PriorityLaunchJobs[$other]
        if($tracked.FikaIdentity.Path -eq $managerPath -and @($tracked.Owner.Snapshot()).Count){
            throw [IO.InvalidDataException]::new('Another profile already owns Fika in this SPT folder. Stop that manager before starting another.')
        }
    }

    $launchOwner=$null;$process=$null
    try {
        # Fika may exit immediately after starting its child, even at Default.
        $launchOwner=[Ecc.PriorityLaunchJob]::StartSuspended($managerPath,'',$root,$false,$true)
        $process=$launchOwner.RootProcess
        if (-not $process) {
            throw 'Process.Start returned no process.'
        }

        $SharedState.FikaHeadlessManagers[$key] = @{
            Pid       = $process.Id
            Process   = $process
            Path      = $managerPath
            StartTime = $process.StartTime
        }
        [void](Set-EccLaunchedProcessPriority -Process $process -Profile $Profile -SharedState $SharedState -Source Fika -TrackDefaultLaunch)
        Register-EccPriorityLaunchJob $SharedState $key Fika $launchOwner
        $registered=$SharedState.PriorityLaunchJobs[$key+':Fika']
        $registered.FikaIdentity=@{Prefix=$key;Path=$managerPath;Launch=$registered.Generation;Owner=$launchOwner.Generation}
        $launchOwner.Resume()
        _Log "[$($Profile.GameName)] Started Fika Headless Manager (PID $($process.Id)) from '$managerPath'."
        return $true
    } catch {
        $startFailure=$_
        $nativeFailure=Get-EccPriorityLaunchFailure $startFailure
        $startReason=if($nativeFailure.OriginalFailure){$nativeFailure.OriginalFailure.Message}else{$startFailure.Exception.Message}
        try{
            try{[void](_CompleteFailedPriorityLaunch $SharedState $key Fika $launchOwner $process $startFailure)}
            catch{_Log 'Suspended Fika cleanup or publication is unconfirmed; any retained owner must be released before another launch.' -Level ERROR}
            _Log "[$($Profile.GameName)] Failed to start Fika Headless Manager: $startReason" -Level WARN
        }catch{throw $startFailure} # Reporting must not replace the launch cause.
        return $false
    }
    }finally{[Threading.Monitor]::Exit($fikaGate)}
}

function Stop-FikaHeadlessManager {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return $false }
    Initialize-ServerManager -SharedState $SharedState
    $fikaGate=_GetFikaLifecycleGate $SharedState
    [Threading.Monitor]::Enter($fikaGate)
    try {
    $key = $Prefix.ToUpperInvariant()
    if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$key+':Fika']){Resolve-EccFailedPriorityLaunch $SharedState $key Fika;return $true}
    Assert-EccDesktopFikaOwner $SharedState $key
    if($SharedState.PriorityLaunchJobs -and $SharedState.PriorityLaunchJobs.ContainsKey($key+':Fika')){
        Stop-EccPriorityLaunchJob $SharedState $key Fika
        $SharedState.FikaHeadlessManagers.Remove($key)
        return $true
    }
    if (-not $SharedState.FikaHeadlessManagers.ContainsKey($key)) { return $false }

    $entry = $SharedState.FikaHeadlessManagers[$key]
    try {
        if(-not $entry.ContainsKey('StopProcessIdentities')){$entry.StopProcessIdentities=@(_GetProcessTreeIdentities -RootPid ([int]$entry.Pid) -ExpectedStartedUtc $(if($entry.StartTime){([datetime]$entry.StartTime).ToUniversalTime().Ticks}else{0}))}
        $managerPid = [int]$entry.Pid
        $process = Get-Process -Id $managerPid -ErrorAction SilentlyContinue
        if ($process -and -not $process.HasExited) {
            _StopProcessIdentities -Identities @($entry.StopProcessIdentities)
            _Log "Stopped Fika Headless Manager (PID $managerPid)."
        }
    } catch {
        _Log "Failed to stop Fika Headless Manager for ${key}: $($_.Exception.Message)" -Level ERROR
        throw
    }
    _StopProcessIdentities -Identities @($entry.StopProcessIdentities)
    if($entry.Process -is [IDisposable]){$entry.Process.Dispose()}
    $SharedState.FikaHeadlessManagers.Remove($key)
    return $true
    }finally{[Threading.Monitor]::Exit($fikaGate)}
}

function Set-JoinableServerRuntimeState {
    param(
        [string]$Prefix,
        [string]$Detail = 'Server is joinable and accepting connections.',
        [switch]$Force,
        [hashtable]$SharedState = $script:State,
        [ValidateSet('unspecified','game_signal')][string]$EvidenceSource='unspecified'
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $runtimeCode = ''
    $currentCount = -1

    try {
        $runtime = Get-ServerRuntimeState -Prefix $key -SharedState $SharedState
        if ($runtime) { $runtimeCode = [string]$runtime.Code }
    } catch { $runtimeCode = '' }

    try {
        if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $currentCount = [int]$SharedState.LatestPlayerCounts[$key]
        }
    } catch { $currentCount = -1 }

    $runtimeCode = $runtimeCode.ToLowerInvariant()
    # A boot message or an empty /who response does not prove Hytale is authenticated.
    if ($SharedState.Profiles[$key].KnownGame -eq 'Hytale' -and -not (Test-EccHytaleJoinable $SharedState $key)) { return }
    if ($SharedState.Profiles[$key].KnownGame -eq 'Palworld' -and !(_TestPalworldRosterReady $SharedState $key)) { return }
    if (-not $Force -and $currentCount -le 0 -and $runtimeCode -in @('waiting_first_player','idle_wait','idle_shutdown','waiting_restart')) {
        return
    }

    try{if($EvidenceSource -eq 'game_signal' -and $SharedState.Profiles -and (_TestProfileGame -Profile $SharedState.Profiles[$key] -KnownGame 'Palworld')){
        $evidence=New-EccReadinessEvidence game_signal;$evidence.Policy='existing_caller';Publish-EccReadinessEvidence $evidence $SharedState $key
    }}catch{}
    if(-not $PSBoundParameters.ContainsKey('Detail')){
        try{if($SharedState.ReadinessHealth[$key].Latest){$qualified=Get-EccReadinessSummary $SharedState.ReadinessHealth[$key].Latest.source;if($qualified){$Detail=$qualified}}}catch{}
    }
    Set-ServerRuntimeState -Prefix $key -State 'online' -Detail $Detail -SharedState $SharedState
    try {
        $profile = _GetProfile $key
        if ($profile) {
            Start-FikaHeadlessManager -Prefix $key -Profile $profile -SharedState $SharedState | Out-Null
        }
    } catch {
        _Log "[$key] Fika Headless Manager launch check failed: $($_.Exception.Message)" -Level WARN
    }
}

function Set-ObservedPlayersServerRuntimeState {
    param(
        [string]$Prefix,
        [int]$Count = 0,
        [hashtable]$SharedState = $script:State,
        [ValidateSet('existing_observation','rest_aggregate')][string]$EvidenceSource='existing_observation'
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $resolvedCount = [Math]::Max(0, [int]$Count)
    if($SharedState.Profiles[$key].KnownGame -eq 'Hytale' -and !(Test-EccHytaleJoinable $SharedState $key)){return}
    if($SharedState.Profiles[$key].KnownGame -eq 'Palworld' -and
       (!(_TestPalworldRosterReady $SharedState $key) -or $resolvedCount -ne $SharedState.PlayerObservationHealth[$key].Receipt.Count)){return}
    if ($resolvedCount -gt 0) {
        try{if($EvidenceSource -eq 'existing_observation' -and $SharedState.Profiles -and (_TestProfileGame -Profile $SharedState.Profiles[$key] -KnownGame 'Palworld')){
            $evidence=New-EccReadinessEvidence reported_players;$evidence.Policy='existing_caller';$evidence.ReportedPlayers=[long]$resolvedCount;Publish-EccReadinessEvidence $evidence $SharedState $key
        }}catch{}
        $playerDetail="{0} player(s) online." -f $resolvedCount
        if($EvidenceSource -eq 'rest_aggregate'){
            $playerDetail="{0} player(s) in the retained REST roster. {1}" -f $resolvedCount,(Get-EccReadinessSummary $SharedState.ReadinessHealth[$key].Latest.source)
        }
        Set-ServerRuntimeState -Prefix $key -State 'online' -Detail $playerDetail -SharedState $SharedState
        return
    }

    Set-JoinableServerRuntimeState -Prefix $key -SharedState $SharedState
}

function _MaybePromoteJoinableFromCommandResponse {
    param(
        [string]$Prefix,
        [string]$Signal,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or [string]::IsNullOrWhiteSpace($Signal) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $profile = _GetProfile $key
    if (-not $profile -or -not (_ProfileUsesDeferredReadySignal -Profile $profile)) { return }
    if ($profile.KnownGame -eq 'Palworld') { return } # REST owns the ready transition.
    if ($profile.KnownGame -eq 'Hytale' -and -not (Test-EccHytaleJoinable $SharedState $key)) { return }
    if (-not $SharedState.RunningServers.ContainsKey($key)) { return }

    $runtimeCode = ''
    try {
        $runtime = Get-ServerRuntimeState -Prefix $key -SharedState $SharedState
        if ($runtime) { $runtimeCode = [string]$runtime.Code }
    } catch { $runtimeCode = '' }
    $runtimeCode = $runtimeCode.ToLowerInvariant()
    if ($runtimeCode -notin @('starting','waiting_first_player','idle_wait')) { return }

    $normalizedSignal = "$Signal".Trim().ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($normalizedSignal)) { return }

    if (-not $SharedState.ContainsKey('CommandReadySignalState') -or -not $SharedState.CommandReadySignalState) {
        $SharedState['CommandReadySignalState'] = [hashtable]::Synchronized(@{})
    }

    $entry = $null
    if ($SharedState.CommandReadySignalState.ContainsKey($key)) {
        $entry = $SharedState.CommandReadySignalState[$key]
    }
    if ($entry -isnot [hashtable]) {
        $entry = @{
            Count       = 0
            Commands    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            Promoted    = $false
            LastAt      = $null
        }
    } elseif ($entry.Commands -isnot [System.Collections.Generic.HashSet[string]]) {
        $rehydratedCommands = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($cmd in @($entry.Commands)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$cmd)) { [void]$rehydratedCommands.Add([string]$cmd) }
        }
        $entry.Commands = $rehydratedCommands
    }

    [void]$entry.Commands.Add($normalizedSignal)
    $entry.Count = [int]$entry.Count + 1
    $entry.LastAt = Get-Date

    $promotionThreshold = 2
    if ($normalizedSignal -eq 'pz-players-header') {
        $promotionThreshold = 1
    }

    $shouldPromote = (-not [bool]$entry.Promoted) -and ([int]$entry.Count -ge $promotionThreshold)
    if ($shouldPromote) {
        $detail = "Server produced repeated player/query responses and is assumed joinable pending log confirmation."
        try {
            Set-JoinableServerRuntimeState -Prefix $key -Force -Detail $detail -SharedState $SharedState
            try {
                if ($SharedState.ContainsKey('ServerStartNotified') -and $SharedState.ServerStartNotified) {
                    $SharedState.ServerStartNotified[$key] = $true
                }
            } catch { }
            try {
                Send-DiscordGameEvent -Profile $profile -Prefix $key -Event 'joinable' -Tag 'JOINABLE' -SharedState $SharedState | Out-Null
            } catch {
                $suppressJoinable = $false
                try {
                    $suppressJoinable = [bool](_ShouldSuppressDiscordLifecycleWebhook -Prefix $key -Tag 'JOINABLE' -SharedState $SharedState)
                } catch { $suppressJoinable = $false }

                if (-not $suppressJoinable) {
                    try { _SendDiscordNotice (New-DiscordGameMessage -Profile $profile -Prefix $key -Event 'joinable') } catch { }
                }
            }
            $entry.Promoted = $true
            _Log "[$($profile.GameName)] Promoted to joinable after $($entry.Count) successful response signal(s): $(@($entry.Commands) -join ', ')." -Level INFO
        } catch { }
    }

    $SharedState.CommandReadySignalState[$key] = $entry
}

function _ProfileUsesDeferredReadySignal {
    param([hashtable]$Profile)

    if ($null -eq $Profile) { return $false }

    return (
        (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'Hytale') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'Valheim') -or
        (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'Satisfactory') -or
        (_TestProfileGame -Profile $Profile -KnownGame 'SPT')
    )
}

function _GetSystemMemorySnapshot {
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
    $totalBytes = [double]$os.TotalVisibleMemorySize * 1KB
    $freeBytes  = [double]$os.FreePhysicalMemory * 1KB
    $usedBytes  = [Math]::Max(0.0, $totalBytes - $freeBytes)
    $usedPercent = if ($totalBytes -gt 0) { [Math]::Round(($usedBytes / $totalBytes) * 100, 1) } else { 0.0 }
    $freeGb = [Math]::Round(($freeBytes / 1GB), 2)
    $usedGb = [Math]::Round(($usedBytes / 1GB), 2)
    $totalGb = [Math]::Round(($totalBytes / 1GB), 2)

    return [ordered]@{
        TotalBytes   = [int64][Math]::Round($totalBytes)
        FreeBytes    = [int64][Math]::Round($freeBytes)
        UsedBytes    = [int64][Math]::Round($usedBytes)
        TotalGb      = $totalGb
        FreeGb       = $freeGb
        UsedGb       = $usedGb
        UsedPercent  = $usedPercent
    }
}

function _GetProfileStartRamGuard {
    param([hashtable]$Profile)

    $maxUsedPercent = 0.0
    $minFreeGb = 0.0

    try {
        if ($null -ne $Profile.BlockStartIfRamPercentUsed) {
            [void][double]::TryParse("$($Profile.BlockStartIfRamPercentUsed)", [ref]$maxUsedPercent)
        }
    } catch { $maxUsedPercent = 0.0 }

    try {
        if ($null -ne $Profile.BlockStartIfFreeRamBelowGB) {
            [void][double]::TryParse("$($Profile.BlockStartIfFreeRamBelowGB)", [ref]$minFreeGb)
        }
    } catch { $minFreeGb = 0.0 }

    return [ordered]@{
        MaxUsedPercent = [Math]::Max(0.0, $maxUsedPercent)
        MinFreeGb      = [Math]::Max(0.0, $minFreeGb)
    }
}

function Test-StartBlockedByRam {
    param([hashtable]$Profile)

    $guard = _GetProfileStartRamGuard -Profile $Profile
    $hasPercentRule = ($guard.MaxUsedPercent -gt 0)
    $hasFreeRule = ($guard.MinFreeGb -gt 0)

    if (-not $hasPercentRule -and -not $hasFreeRule) {
        return [ordered]@{
            Blocked  = $false
            Reason   = ''
            Summary  = ''
            Snapshot = $null
            Guard    = $guard
        }
    }

    $snapshot = _GetSystemMemorySnapshot
    $reasons = New-Object 'System.Collections.Generic.List[string]'

    if ($hasPercentRule -and $snapshot.UsedPercent -ge $guard.MaxUsedPercent) {
        $reasons.Add(("RAM usage is {0}% (limit {1}%)." -f $snapshot.UsedPercent, $guard.MaxUsedPercent)) | Out-Null
    }
    if ($hasFreeRule -and $snapshot.FreeGb -lt $guard.MinFreeGb) {
        $reasons.Add(("Free RAM is {0} GB (minimum {1} GB)." -f $snapshot.FreeGb, $guard.MinFreeGb)) | Out-Null
    }

    $summary = if ($reasons.Count -gt 0) {
        "Start blocked by RAM guard: " + ($reasons -join ' ')
    } else {
        ''
    }

    return [ordered]@{
        Blocked  = ($reasons.Count -gt 0)
        Reason   = ($reasons -join ' ')
        Summary  = $summary
        Snapshot = $snapshot
        Guard    = $guard
    }
}

function _GetProfileStartupTimeoutSeconds {
    param([hashtable]$Profile)

    $timeoutSeconds = 300
    $knownGame = ''
    try {
        if ($Profile) {
            if ($Profile.ContainsKey('KnownGame') -and -not [string]::IsNullOrWhiteSpace([string]$Profile.KnownGame)) {
                $knownGame = [string]$Profile.KnownGame
            } elseif ($Profile.ContainsKey('Prefix')) {
                switch (("$($Profile.Prefix)").ToUpperInvariant()) {
                    'PZ' { $knownGame = 'ProjectZomboid' }
                }
            }
        }
    } catch { $knownGame = '' }

    # Project Zomboid can take materially longer to produce a trusted ready signal
    # than the other profiles, especially on large modded worlds.
    if ($knownGame -eq 'ProjectZomboid') {
        $timeoutSeconds = 600
    }

    try {
        if ($null -ne $Profile.StartupTimeoutSeconds) {
            $candidate = 0
            if ([int]::TryParse("$($Profile.StartupTimeoutSeconds)", [ref]$candidate) -and $candidate -gt 0) {
                $timeoutSeconds = $candidate
            }
        }
    } catch { }

    if ($knownGame -eq 'ProjectZomboid' -and $timeoutSeconds -lt 600) {
        $timeoutSeconds = 600
    }

    return $timeoutSeconds
}

function _GetLifecyclePublishedOwnership {
    param([hashtable]$SharedState,[string]$Prefix,[switch]$IncludeFailedServerLaunch)
    $result=@{Known=$true;Retained=0L;Tracked='unknown'}
    foreach($name in @('RunningServers','LogWriters','StdinHandles','FikaHeadlessManagers','PriorityLaunchJobs')){
        try{
            $table=$SharedState[$name]
            if($null -eq $table){if($name -eq 'RunningServers'){$result.Known=$false};continue}
            if($table -isnot [Collections.IDictionary]){$result.Known=$false;continue}
            if($name -eq 'PriorityLaunchJobs'){
                foreach($key in @($table.Keys)){if(([string]$key).StartsWith($Prefix+':',[StringComparison]::OrdinalIgnoreCase)){$result.Retained++}}
            }else{
                $present=$table.Contains($Prefix)
                if($present){$result.Retained++}
                if($name -eq 'RunningServers'){$result.Tracked=if($present){'present'}else{'absent'}}
            }
        }catch{$result.Known=$false}
    }
    if ($IncludeFailedServerLaunch) {
        try {
            if ($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches.ContainsKey($Prefix+':Server')) { $result.Retained++ }
        } catch { $result.Known=$false }
    }
    # Published owner tables only. Absence is not an independent native exit probe.
    return $result
}

function _NewLifecycleOutcome {
    param([ValidateSet('startup_failure','idle_7dtd_signal','idle_first_player','idle_after_leave','recovery')][string]$Trigger,[hashtable]$SharedState,[string]$Prefix,[guid]$OriginId=[guid]::Empty)
    $before=_GetLifecyclePublishedOwnership $SharedState $Prefix -IncludeFailedServerLaunch:($Trigger -ne 'recovery')
    @{Id=[guid]::NewGuid().ToString('N');OriginId=$(if($OriginId -ne [guid]::Empty){$OriginId.ToString('N')}else{$null});Trigger=$Trigger;Clock=[Diagnostics.Stopwatch]::StartNew();Phase='prepare';FailurePhase='none';Failure='none';Error=$null;
      StopCall='not_attempted';StopState=$(if($Trigger -eq 'recovery'){'not_assessed'}else{'unconfirmed'});Before=$before;After=$null;Recovery='not_assessed';Launch='not_attempted';Outcome='interrupted';RuntimePublication='not_attempted';RuleCleared=$false;Attempt=$null;Maximum=$null;
      FinalError=$null;FinalFailure='none';FinalFailurePhase='none'}
}

function _InvokeObservedLifecycleStop {
    param($Receipt,[string]$Prefix,[hashtable]$SharedState,$ExpectedAutomaticEntry)
    $Receipt.Phase='stop_call'
    try{
        $result=if($ExpectedAutomaticEntry){Invoke-SafeShutdown -Prefix $Prefix -Quiet -SkipInGameAnnouncements -ExpectedAutomaticEntry $ExpectedAutomaticEntry}
                else{Invoke-SafeShutdown -Prefix $Prefix -Quiet -SkipInGameAnnouncements}
        $Receipt.StopCall=if($result -is [bool]){if($result){'returned_true'}else{'returned_false'}}else{'returned_unknown'}
    }catch{
        $Receipt.StopCall='threw';$Receipt.Error=$_;$Receipt.Failure=Get-EccHttpFailureKind $_;$Receipt.FailurePhase='stop_call'
    }
    $Receipt.After=_GetLifecyclePublishedOwnership $SharedState $Prefix -IncludeFailedServerLaunch
    if($Receipt.StopCall -eq 'returned_true' -and $Receipt.After.Known -and $Receipt.After.Retained -eq 0){$Receipt.StopState='adapter_completed_ownership_clear'}
}

function _PublishLifecycleOutcome {
    param($Receipt,[hashtable]$SharedState)
    try{
        $observedAttempt=$null;$observedMaximum=$null
        if($null -ne $Receipt.Attempt -and $Receipt.Attempt -ge 0){$observedAttempt=[long]$Receipt.Attempt}
        if($null -ne $Receipt.Maximum -and $Receipt.Maximum -ge 0){$observedMaximum=[long]$Receipt.Maximum}
        $row=@{id=$Receipt.Id;originId=$Receipt.OriginId;trigger=$Receipt.Trigger;phase=$Receipt.Phase;failurePhase=$Receipt.FailurePhase;failure=$Receipt.Failure;finalFailure=$Receipt.FinalFailure;finalFailurePhase=$Receipt.FinalFailurePhase;stopCall=$Receipt.StopCall;stopState=$Receipt.StopState;
            recovery=$Receipt.Recovery;launch=$Receipt.Launch;outcome=$Receipt.Outcome;runtimePublication=$Receipt.RuntimePublication;ruleCleared=[bool]$Receipt.RuleCleared;attempt=$observedAttempt;maximum=$observedMaximum;
            beforeKnown=[bool]$Receipt.Before.Known;beforeRetained=[long]$Receipt.Before.Retained;beforeTracked=$Receipt.Before.Tracked;afterKnown=$false;afterRetained=$null;afterTracked='unknown';
            elapsedMs=$Receipt.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o')}
        if($Receipt.After){$row.afterKnown=[bool]$Receipt.After.Known;$row.afterRetained=[long]$Receipt.After.Retained;$row.afterTracked=$Receipt.After.Tracked}
        $SharedState.LifecycleLastOutcome=$row
        if($Receipt.Error){try{$Receipt.Error.Exception.Data['Ecc.LifecycleOutcome']=$row;$Receipt.Error.Exception.GetBaseException().Data['Ecc.LifecycleOutcome']=$row}catch{}}
        if($Receipt.FinalError){try{$Receipt.FinalError.Exception.Data['Ecc.LifecycleOutcome']=$row;$Receipt.FinalError.Exception.GetBaseException().Data['Ecc.LifecycleOutcome']=$row}catch{}}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::LifecycleOutcome($row)}}catch{}
    }catch{}
}

function _CompleteIdleLifecycleStop {
    param([string]$Prefix,[hashtable]$Profile,[hashtable]$SharedState,$Activity,[string]$Reason,[string]$Trigger,$ExpectedEntry,$Settings)
    $running = $SharedState.RunningServers
    $dueAt = $Activity.ShutdownDueAt
    $rule = $Activity.PendingRule
    [Threading.Monitor]::Enter($running.SyncRoot)
    try {
        if (-not [object]::ReferenceEquals($running[$Prefix],$ExpectedEntry) -or -not $ExpectedEntry) { return $false }
        $previous = $ExpectedEntry.IdleShutdownAttempt
        if ($previous.Active) { return $true }
        if ($previous -and $previous.Trigger -eq $Trigger -and $previous.DueAt -eq $dueAt) { return $true }
        $attempt = @{Trigger=$Trigger; DueAt=$dueAt; Active=$true; EvidenceId=$Activity.EvidenceId}
        if ($ExpectedEntry -is [Collections.IDictionary]) { $ExpectedEntry['IdleShutdownAttempt'] = $attempt }
        else { Add-Member -InputObject $ExpectedEntry -NotePropertyName IdleShutdownAttempt -NotePropertyValue $attempt -Force }
    } finally { [Threading.Monitor]::Exit($running.SyncRoot) }

    $stillDue = {
        if (-not [object]::ReferenceEquals($running[$Prefix],$ExpectedEntry)) { return $false }
        if ($SharedState.Profiles -and ![object]::ReferenceEquals($SharedState.Profiles[$Prefix],$Profile)){return $false}
        if ([string]$Profile.ShutdownIfNoPlayersAfterStartupMinutes -cne $Settings.ShutdownIfNoPlayersAfterStartupMinutes -or
            [string]$Profile.ShutdownIfEmptyAfterLastPlayerLeavesMinutes -cne $Settings.ShutdownIfEmptyAfterLastPlayerLeavesMinutes){return $false}
        if ($SharedState.PlayerActivityState -and -not [object]::ReferenceEquals($SharedState.PlayerActivityState[$Prefix],$Activity)) { return $false }
        if ($Activity.PendingRule -ne $rule -or $Activity.ShutdownDueAt -ne $dueAt) { return $false }
        if ($Activity.EvidenceId -ne $attempt.EvidenceId -or !(_TestCurrentPlayerEvidence $SharedState $Prefix $Activity)) {return $false}
        return ($Trigger -eq 'idle_after_leave' -or $null -eq $Activity.FirstPlayerSeenAt)
    }
    $receipt = $null
    try {
        if (-not (& $stillDue)) { return $false }
        $notice = "Idle shutdown triggered | $Reason"
        try { _Log "[$($Profile.GameName)] $notice" -Level WARN }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        try { _GameLog -Prefix $Prefix -Line "[WARN] $notice" }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        if (-not (& $stillDue)) { return $false }
        try { Set-ServerRuntimeState -Prefix $Prefix -State 'idle_shutdown' -Detail $Reason -SharedState $SharedState }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }

        # Notifications and the display can yield to a newer session or a new player observation.
        if (-not (& $stillDue)) { return $false }

        $receipt = _NewLifecycleOutcome $Trigger $SharedState $Prefix
        _InvokeObservedLifecycleStop $receipt $Prefix $SharedState $ExpectedEntry
        $current = $running[$Prefix]
        if ($current -and -not [object]::ReferenceEquals($current,$ExpectedEntry)) {
            $receipt.Outcome = 'handled_unconfirmed'
            return $true
        }
        $receipt.Phase='runtime_publish'; $receipt.RuntimePublication='attempted'
        if ($receipt.StopState -eq 'adapter_completed_ownership_clear') {
            Set-ServerRuntimeState -Prefix $Prefix -State 'stopped' -Detail ("Idle shutdown adapter completed; published ownership is clear. {0}" -f $Reason) -SharedState $SharedState
            $receipt.RuntimePublication='returned'; $receipt.Phase='rule_clear'
            $Activity.PendingRule=''; $Activity.ShutdownDueAt=$null; $receipt.RuleCleared=$true; $receipt.Outcome='handled_completed'
        } else {
            Set-ServerRuntimeState -Prefix $Prefix -State 'blocked' -Detail 'Idle timeout handled; shutdown or cleanup completion is unconfirmed. Check retained ownership before another lifecycle action.' -SharedState $SharedState
            $receipt.RuntimePublication='returned'; $receipt.Outcome='handled_unconfirmed'
            try { _LogProfileError -Prefix $Prefix -Profile $Profile -Action 'idle-shutdown-stop' -Function '_CheckIdleShutdown' -Message 'Idle stop did not confirm both adapter completion and clear published ownership.' -ErrorRecord $receipt.Error -CategoryOnly -Fallback 'The idle rule and due time are retained; no stop retry was added.' -Recovery 'Review server status and tracked resources.' -Level WARN }
            catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        }
        return $true
    } catch {
        if ($receipt) {
            $receipt.FinalError=$_; $receipt.FinalFailure=Get-EccHttpFailureKind $_; $receipt.FinalFailurePhase=$receipt.Phase
            if (-not $receipt.Error) { $receipt.Error=$_; $receipt.Failure=$receipt.FinalFailure; $receipt.FailurePhase=$receipt.Phase }
            $receipt.Outcome='interrupted'
        }
        throw
    } finally {
        if ($receipt) {
            try { [void](_Webhook (New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event 'idle_shutdown' -Values @{Reason=$Reason;StopState=$receipt.StopState}) -PassThru) }
            catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
            _PublishLifecycleOutcome $receipt $SharedState
        }
        [Threading.Monitor]::Enter($running.SyncRoot)
        try {
            if ($receipt) { $attempt.Active=$false }
            elseif ($ExpectedEntry -is [Collections.IDictionary]) { $ExpectedEntry.Remove('IdleShutdownAttempt') }
            else { $ExpectedEntry.PSObject.Properties.Remove('IdleShutdownAttempt') }
        } finally { [Threading.Monitor]::Exit($running.SyncRoot) }
    }
}

function _HandleStartupFailure {
    param([string]$Prefix,[hashtable]$Profile,[hashtable]$SharedState,[string]$Reason,$ExpectedEntry)
    $key = $Prefix.ToUpperInvariant()
    $running = $SharedState.RunningServers
    [Threading.Monitor]::Enter($running.SyncRoot)
    try {
        $entry = $running[$key]
        if (-not $entry -or $entry.StartupTimeoutDecision -or
            ($ExpectedEntry -and -not [object]::ReferenceEquals($entry,$ExpectedEntry))) { return }
        if ($entry -is [Collections.IDictionary]) { $entry['StartupTimeoutDecision'] = 'handling' }
        else { Add-Member -InputObject $entry -NotePropertyName StartupTimeoutDecision -NotePropertyValue handling -Force }
    } finally { [Threading.Monitor]::Exit($running.SyncRoot) }

    $committed = $false
    $admission = @{Queued=$false; Publication='not_attempted'}
    $receipt = $null
    $action = ''
    try {
        $receipt = _NewLifecycleOutcome startup_failure $SharedState $key
        $message = if ([string]::IsNullOrWhiteSpace($Reason)) { 'Startup failed before the server became ready.' } else { $Reason }
        $summary = "Startup health check failed | $message"
        try { $gameName = _GetNotificationGameName $Profile $key; _Log "[$gameName] $summary" -Level WARN }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        try { _GameLog -Prefix $key -Line "[WARN] $summary" }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }

        # A new registration or a readiness event can arrive while the warning is being written.
        if (-not [object]::ReferenceEquals($running[$key],$entry) -or
            ($ExpectedEntry -and (Get-ServerRuntimeState -Prefix $key -SharedState $SharedState).Code -ne 'starting')) { return }
        # A startup deadline is not evidence of an empty or dead server.
        # Late logins and failed probes must not turn a warning into a kill.
        if($Profile.KnownGame -eq 'ProjectZomboid' -or !$SharedState.PlayerActivityState -or
           !(_TestCurrentPlayerEvidence $SharedState $key $SharedState.PlayerActivityState[$key]) -or
           ($Profile.KnownGame -eq 'Hytale' -and !(Test-EccHytaleJoinable $SharedState $key))){
            $receipt.Outcome='startup_unconfirmed'
            Set-ServerRuntimeState -Prefix $key -State unknown -Detail 'Startup timed out. Verify login and players manually. No stop or restart was sent.' -SharedState $SharedState
            return
        }
        _InvokeObservedLifecycleStop $receipt $key $SharedState $entry
        $uncertain = $receipt.StopState -ne 'adapter_completed_ownership_clear'
        if ($uncertain) {
            try { _Log 'Startup failure stop/cleanup completion is unconfirmed; recovery status remains qualified.' -Level WARN }
            catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        }

        $currentEntry = $running[$key]
        if ($currentEntry -and -not [object]::ReferenceEquals($currentEntry,$entry)) {
            $receipt.Recovery = 'ownership_blocked'
            $receipt.Outcome = 'startup_handled'
            return
        }
        $receipt.Phase = 'budget'
        $autoRestart = $null -eq $Profile.EnableAutoRestart -or [bool]$Profile.EnableAutoRestart
        if ($autoRestart) {
            $counterKey = $key+'_'+(Get-Date).ToString('yyyyMMddHH')
            $count = [int]$SharedState.RestartCounters[$counterKey]
            $max = if ($null -eq $Profile.MaxRestartsPerHour) { 5 } else { [int]$Profile.MaxRestartsPerHour }
            $receipt.Maximum = [long]$max
        }

        if ($autoRestart -and $count -lt $max) {
            $delay = if ($null -eq $Profile.RestartDelaySeconds) { 10 } else { [Math]::Max(0,[int]$Profile.RestartDelaySeconds) }
            $attempt = $count + 1
            $receipt.Attempt = [long]$attempt
            $receipt.Phase = 'recovery_admission'
            $action = "Recovery request queued in ${delay}s (attempt $attempt/$max)."
            if ($uncertain) { $action += ' Prior shutdown is unconfirmed; existing launch ownership guards still apply.' }
            try {
                _SchedulePendingAutoRestart -Prefix $key -Profile $Profile -SharedState $SharedState -DelaySeconds $delay -Attempt $attempt -MaxAttempts $max -ShutdownState $receipt.StopState -AdmissionReceipt $admission -OutcomeId ([guid]$receipt.Id) -CounterKey $counterKey
            } finally {
                $committed = $admission.Queued
                $receipt.RuntimePublication = $admission.Publication
                $receipt.Recovery = if (-not $committed) { 'not_observed' } elseif ($admission.Publication -eq 'returned') { 'queued' } else { 'queued_publication_unconfirmed' }
            }
        } else {
            if ($autoRestart) {
                $receipt.Recovery = 'budget_exhausted'
                $receipt.Attempt = [long]$count
                $detail = "Startup failed and auto-restart is suspended after $count failures this hour."
                $action = "Auto-restart is suspended after $count failure(s) this hour."
            } else {
                $receipt.Recovery = 'disabled'
                $detail = $message
                $action = 'Auto-restart is disabled.'
            }
            if ($uncertain) { $action += ' Shutdown or cleanup completion is unconfirmed.' }
            elseif (-not $autoRestart) { $action += ' The shutdown adapter completed.' }
            $receipt.Phase = 'recovery_cleanup'
            _ClearPendingAutoRestart -Prefix $key -SharedState $SharedState
            $committed = $true
            $receipt.Phase = 'runtime_publish'
            $receipt.RuntimePublication = 'attempted'
            Set-ServerRuntimeState -Prefix $key -State 'startup_failed' -Detail $detail -SharedState $SharedState
            $receipt.RuntimePublication = 'returned'
        }
        $receipt.Outcome = 'startup_handled'
    } catch {
        if ($receipt) {
            $receipt.FinalError = $_
            $receipt.FinalFailure = Get-EccHttpFailureKind $_
            $receipt.FinalFailurePhase = $receipt.Phase
            if (-not $receipt.Error) { $receipt.Error=$_; $receipt.Failure=$receipt.FinalFailure; $receipt.FailurePhase=$receipt.Phase }
            $receipt.Outcome = 'interrupted'
        }
        throw
    } finally {
        if ($committed) {
            $entry.StartupTimeoutDecision = 'handled'
            try {
                if ($admission.Queued -and $SharedState.PendingAutoRestarts[$key].OriginId -ne $receipt.Id) {
                    $action = 'ECC admitted a recovery request. Its timer is no longer current. Check the server status and retry schedule.'
                    if ($uncertain) { $action += ' Prior shutdown is unconfirmed.' }
                }
                _Webhook (New-DiscordGameMessage -Profile $Profile -Prefix $key -Event 'startup_failed' -Values @{Reason=$message;Action=$action})
            }
            catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        } elseif ($entry -is [Collections.IDictionary]) { $entry.Remove('StartupTimeoutDecision') }
        else { $entry.PSObject.Properties.Remove('StartupTimeoutDecision') }
        if ($receipt) { _PublishLifecycleOutcome $receipt $SharedState }
    }
}

function _CheckStartupHealth {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState
    )

    if (-not $Profile -or -not (_ProfileUsesDeferredReadySignal -Profile $Profile)) { return $false }
    if (-not $SharedState -or -not $SharedState.RunningServers.ContainsKey($Prefix)) { return $false }

    $runtime = Get-ServerRuntimeState -Prefix $Prefix -SharedState $SharedState
    $stateCode = ''
    try { $stateCode = [string]$runtime.Code } catch { $stateCode = '' }
    if ($stateCode.ToLowerInvariant() -ne 'starting') { return $false }

    $entry = $SharedState.RunningServers[$Prefix]
    if ($null -eq $entry -or $null -eq $entry.StartTime -or $entry.StartupTimeoutDecision -eq 'handled') { return $false }
    if ($entry.StartupTimeoutDecision -eq 'handling') { return $true }

    $timeoutSeconds = _GetProfileStartupTimeoutSeconds -Profile $Profile
    if ($timeoutSeconds -le 0) { return $false }

    $elapsedSeconds = ((Get-Date) - [datetime]$entry.StartTime).TotalSeconds
    $elapsedSeconds -= Get-EccHytaleDeviceWaitSeconds -SharedState $SharedState -Prefix $Prefix
    if ($elapsedSeconds -lt $timeoutSeconds) { return $false }

    $reason = "Server process started but no healthy/joinable signal arrived within ${timeoutSeconds}s."
    _HandleStartupFailure -Prefix $Prefix -Profile $Profile -SharedState $SharedState -Reason $reason -ExpectedEntry $entry
    return $true
}

function _GetProfileIdleTimeoutMinutes {
    param(
        [hashtable]$Profile,
        [string]$Key
    )

    $minutes = 0
    try {
        if ($Profile -and $null -ne $Profile[$Key]) {
            $candidate = 0
            if ([int]::TryParse("$($Profile[$Key])", [ref]$candidate) -and $candidate -gt 0) {
                $minutes = $candidate
            }
        }
    } catch { }

    return $minutes
}

function _FormatCountdownShort {
    param([datetime]$DueAt)

    try {
        $remainingSeconds = [Math]::Max(0, [int][Math]::Ceiling(($DueAt - (Get-Date)).TotalSeconds))
        if ($remainingSeconds -lt 60) {
            return "${remainingSeconds}s"
        }

        $minutes = [Math]::Floor($remainingSeconds / 60)
        $seconds = $remainingSeconds % 60
        if ($seconds -le 0) {
            return "${minutes}m"
        }

        return "${minutes}m ${seconds}s"
    } catch {
        return 'soon'
    }
}

function _FormatSignalWaitRuntimeDetail {
    param(
        [string]$StateCode,
        [datetime]$DueAt
    )

    $isEmptyWait = ("$StateCode".ToLowerInvariant() -eq 'idle_wait')
    $baseText = if ($isEmptyWait) {
        'Server empty. Idle shutdown'
    } else {
        'Waiting for first player. Idle shutdown'
    }

    if ($DueAt) {
        try {
            if (((Get-Date) - $DueAt).TotalSeconds -ge 0) {
                return "$baseText overdue."
            }
        } catch { }

        return "$baseText in $(_FormatCountdownShort -DueAt $DueAt)."
    }

    if ($isEmptyWait) {
        return 'Server empty. Idle shutdown pending trusted player data.'
    }

    return 'Waiting for first player. Idle shutdown pending trusted player data.'
}

function _ResetPlayerActivityTracking {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $startupAt = Get-Date
    try {
        if ($SharedState.RunningServers.ContainsKey($key) -and $SharedState.RunningServers[$key].StartTime) {
            $startupAt = [datetime]$SharedState.RunningServers[$key].StartTime
        }
    } catch { }

    try {
        if ($SharedState.ContainsKey('LatestPlayers') -and $SharedState.LatestPlayers.ContainsKey($key)) {
            $SharedState.LatestPlayers.Remove($key) | Out-Null
        }
    } catch { }
    try {
        if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $SharedState.LatestPlayerCounts.Remove($key) | Out-Null
        }
    } catch { }
    try {
        if ($SharedState.ContainsKey('LatestPlayerObservedAt') -and $SharedState.LatestPlayerObservedAt.ContainsKey($key)) {
            $SharedState.LatestPlayerObservedAt.Remove($key) | Out-Null
        }
    } catch { }
    if($SharedState.PlayerObservationHealth){$SharedState.PlayerObservationHealth.Remove($key)}

    $SharedState.PlayerActivityState[$key] = [ordered]@{
        StartupAt          = $startupAt
        CurrentCount       = 0
        LastCount          = 0
        LastObservedAt     = $null
        FirstPlayerSeenAt  = $null
        LastNonZeroAt      = $null
        LastBecameEmptyAt  = $null
        DetectionSupported = $false
        DetectionAvailable = $false
        DetectionSource    = ''
        Note               = ''
        PendingRule        = ''
        ShutdownDueAt      = $null
    }
}

# Player evidence is private to this profile generation. Only scalar receipts
# cross into diagnostics. No names, response text, paths or credentials.
function _PlayerSessionTicks($SharedState,$Key) {
    try{
        $at=$SharedState.RunningServers[$Key].StartTime
        if($at -is [datetime]){return $at.ToUniversalTime().Ticks}
    }catch{}
    return 0L
}
function _PlayerCountValue($Value) {
    $number=0
    if(($Value -is [int] -or $Value -is [long] -or $Value -is [string]) -and
       [int]::TryParse([string]$Value,[ref]$number) -and $number -ge 0){return $number}
}
function _PlayerEvidenceOwner($SharedState,$Key) {
    if(!$SharedState.ContainsKey('PlayerObservationHealth')){$SharedState.PlayerObservationHealth=[hashtable]::Synchronized(@{})}
    $map=$SharedState.PlayerObservationHealth
    $session=_PlayerSessionTicks $SharedState $Key
    [Threading.Monitor]::Enter($map.SyncRoot)
    try{
        $owner=$map[$Key]
        $entry=$SharedState.RunningServers[$Key]
        if(!$owner -or $owner.SessionTicks -ne $session -or $owner.ProcessId -ne $entry.Pid -or ![object]::ReferenceEquals($owner.Entry.Target,$entry)){
            $owner=[hashtable]::Synchronized(@{SessionTicks=$session;ProcessId=$entry.Pid;Entry=[WeakReference]::new($entry);OwnerId=[guid]::NewGuid().ToString('N');Failures=0L;Reported=$false;Signature='';LastNotice=0L})
            $map[$Key]=$owner
        }
        return $owner
    }finally{[Threading.Monitor]::Exit($map.SyncRoot)}
}
function _PlayerPollResult($SharedState,$Key,$Result,$Source,$Attempt) {
    $owner=_PlayerEvidenceOwner $SharedState $Key
    if($Attempt -and $owner.OwnerId -ne $Attempt.OwnerId){return}
    if($Attempt -and $Result -ne 'pending' -and $owner.Poll.RequestId -ne $Attempt.RequestId){return}
    $owner.Poll=@{Result=$Result;Source=$Source;RequestId=$(if($Attempt){$Attempt.RequestId}elseif($Result -eq 'success'){$owner.Receipt.RequestId});At=(Get-Date);Throttled=$false}
}
function _StartPlayerPoll($SharedState,$Key,$Source,$PlayerRequest=$null) {
    $owner=_PlayerEvidenceOwner $SharedState $Key
    $attempt=@{OwnerId=$owner.OwnerId;RequestId=[guid]::NewGuid().ToString('N');Started=(Get-Date)}
    if($PlayerRequest){
        if(![object]::ReferenceEquals($SharedState.PlayersRequests[$Key],$PlayerRequest) -or
           $PlayerRequest.SessionStart -ne $SharedState.RunningServers[$Key].StartTime){throw 'The player request expired.'}
        $attempt.RequestId=$PlayerRequest.RequestId
        $attempt.PlayerRequest=$PlayerRequest
    }
    _PlayerPollResult $SharedState $Key 'pending' $Source $attempt
    return $attempt
}
function _GetPlayerObservationSnapshot {
    param([string]$Prefix,[hashtable]$Profile,[hashtable]$SharedState)
    $key=$Prefix.ToUpperInvariant()
    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $owner=_PlayerEvidenceOwner $SharedState $key
    $snapshot=_GetPlayerObservationCore $Prefix $Profile $SharedState
    if(!$snapshot.Supported){
        _TracePlayerObservationDecision $key $Profile $snapshot $SharedState
        return $snapshot
    }
    $poll=$owner.Poll
    $source=if($snapshot.ApiResult -and !$snapshot.Source){'SatisfactoryApi'}elseif($snapshot.Source){$snapshot.Source}elseif($poll){$poll.Source}else{'unknown'}
    $result=if($poll){$poll.Result}else{'not_polled'}
    $stamp=$null;$age=$null;$count=$null;$requestId=$poll.RequestId
    $observationId=$null
    $kind='unavailable';$correlation='unknown'
    if($snapshot.ApiResult){$result=$snapshot.ApiResult;$requestId=$snapshot.RequestId}
    if($snapshot.Available){
        $count=_PlayerCountValue $snapshot.Count
        if($source -eq 'SatisfactoryApi'){
            $stamp=$snapshot.AcquiredAt;$kind='acquired';$correlation='direct';$observationId=$requestId
        }else{
            $kind='reused'
            if($SharedState.LatestPlayerObservedAt){$stamp=$SharedState.LatestPlayerObservedAt[$key]}
            $receipt=$owner.Receipt
            if($receipt -and $receipt.At -eq $stamp -and $receipt.Count -eq $count){
                $correlation=$receipt.Correlation
                $observationId=$receipt.ObservationId
                if($source -ne 'SatisfactoryLog'){$source=$receipt.Source}
            }
            if($source -eq 'SatisfactoryLog'){$kind='fallback'}
        }
        if($null -eq $count){$result='invalid_count';$kind='unavailable'}
        elseif($stamp -isnot [datetime]){$kind='unknown_age'}
        elseif($stamp.ToUniversalTime().Ticks -lt $owner.SessionTicks){$kind='old_session'}
        else{
            $age=((Get-Date)-$stamp).TotalSeconds
            if($age -lt 0){$age=$null;$kind='unknown_age'}
            elseif($kind -eq 'reused'){
                # These are the existing monitor cadences, not new expiry or polling gates.
                $window=switch($snapshot.Source){MinecraftHeartbeat {120};HytaleWhoLog {25};'7DaysToDieTelnet' {25};ProjectZomboidLog {25};PalworldRest {30}}
                if($window -and $age -gt $window){$kind='stale'}
            }
        }
    }
    if((_PlayerSessionTicks $SharedState $key) -ne $owner.SessionTicks){$kind='old_session'}
    if($kind -in 'unavailable','old_session','unknown_age'){
        $snapshot.Available=$false;$snapshot.Count=$null
        if($kind -ne 'unavailable'){$snapshot.Note='Player observation time or server session could not be verified.'}
    }
    if($kind -eq 'unavailable' -and $result -eq 'invalid_count'){$snapshot.Note='Player count is invalid.'}
    $snapshot.ObservedAt=if($snapshot.Available){$stamp}else{$null}
    if($kind -eq 'stale' -and $count -eq 0){$snapshot.Note='Cached empty count is past its normal polling interval.'}
    $snapshot.Throttled=[bool]$poll.Throttled
    $snapshot.ObservationKind=$kind;$snapshot.AgeSeconds=$age;$snapshot.PollResult=$result
    $snapshot.TrustedZero=($snapshot.Available -and $count -eq 0 -and $kind -eq 'acquired' -and $correlation -eq 'direct')
    # A direct roster may have been empty at acquisition. A subsequent
    # failed poll must never inherit that roster's request ID or freshness.
    $snapshot.ObservedZero=($snapshot.Available -and $count -eq 0 -and $correlation -eq 'direct')
    # Diagnostics can show historical evidence. Authorization also requires
    # matching the latest poll and rechecking its age at dispatch.
    $snapshot.EvidenceId=$observationId
    $snapshot.EvidenceOwner=$owner.OwnerId
    try{
        $facts=@{throttled=$snapshot.Throttled;ownerId=$owner.OwnerId;requestId=$requestId;source=$source;kind=$kind;pollResult=$result;correlation=$correlation;ageSeconds=$age;count=$snapshot.Count;trustedZero=$snapshot.TrustedZero;available=$snapshot.Available;sessionKnown=($owner.SessionTicks -gt 0);observedUtc=$null}
        $facts.observationId=$observationId
        $facts.observedZero=$snapshot.ObservedZero
        if($snapshot.ObservedAt){$facts.observedUtc=$stamp.ToUniversalTime().ToString('o')}
        $facts.elapsedMs=([Diagnostics.Stopwatch]::GetTimestamp()-$started)*1000.0/[Diagnostics.Stopwatch]::Frequency
        _PublishPlayerEvidence $SharedState $owner $facts
    }catch{}
    _TracePlayerObservationDecision $key $Profile $snapshot $SharedState
    return $snapshot
}
function _PublishPlayerEvidence($SharedState,$Owner,$Facts) {
    $now=[Diagnostics.Stopwatch]::GetTimestamp()
    $failed=$Facts.pollResult -in 'transport_failed','parse_failed','invalid_count','read_failed','missing','empty','unmatched','invalid_roster','publication_failed' -or $Facts.kind -in 'old_session','unknown_age'
    $signature=$Facts.kind+'|'+$Facts.pollResult+'|'+$Facts.source+'|'+$Facts.correlation+'|'+$Facts.observedZero
    $notice=$null
    [Threading.Monitor]::Enter($Owner.SyncRoot)
    try{
        if($failed){$Owner.Failures++}
        $due=$failed -and ($now-$Owner.LastNotice)/[double][Diagnostics.Stopwatch]::Frequency -ge 30
        $recovered=$Owner.Failures -gt 0 -and !$failed -and $Facts.kind -in 'acquired','reused','fallback' -and $Facts.pollResult -eq 'success'
        $transition=if(!$Owner.Signature){'initial'}elseif($recovered){'recovered'}elseif($Owner.Signature -ne $signature){'changed'}elseif($due){'summary'}
        $Facts.failedVisits=$Owner.Failures
        if($failed -and (!$Owner.Reported -or $due)){$notice='[WARN][Players] Player observation unconfirmed. Source='+$Facts.source+', result='+$Facts.pollResult+', evidence='+$Facts.kind+', affected checks='+$Owner.Failures+'.'}
        elseif($recovered -and $Owner.Reported){$notice='[INFO][Players] Player acquisition returned after an earlier warning. Source='+$Facts.source+'.'}
        if($notice -and $null -ne $SharedState.LogQueue){
            try{$SharedState.LogQueue.Enqueue($notice);$Owner.Reported=$failed;$Owner.LastNotice=$now}catch{}
        }
        if($recovered){$Owner.Failures=0L;$Owner.Reported=$false}
        $Owner.Signature=$signature
        $Facts.transition=$transition
        $Owner.Latest=$Facts
        if(!$transition){return}
        if($due){$Owner.LastNotice=$now}
    }finally{[Threading.Monitor]::Exit($Owner.SyncRoot)}
    try{if([Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::PlayerObservation($Facts)}}catch{}
    if((Test-EccHumanDebugEnabled $SharedState.Settings) -and $null -ne $SharedState.LogQueue){
        $SharedState.LogQueue.Enqueue(('[DEBUG][Players] Source={0}, evidence={1}, poll={2}, correlation={3}, age seconds={4}, snapshot elapsed ms={5:N3}, owner={6}, request={7}.' -f $Facts.source,$Facts.kind,$Facts.pollResult,$Facts.correlation,$Facts.ageSeconds,$Facts.elapsedMs,$Facts.ownerId,$Facts.requestId))
    }
}

function _SetLatestPlayersSnapshot {
    param(
        [string]$Prefix,
        [string[]]$Names = @(),
        [int]$Count = 0,
        [hashtable]$SharedState = $script:State,
        [string]$Source='live_log',$Attempt,[string]$RequestId
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    $safeNames = @()
    foreach ($name in @($Names)) {
        if ([string]::IsNullOrWhiteSpace("$name")) { continue }
        $trimmed = "$name".Trim()
        if ($safeNames -notcontains $trimmed) { $safeNames += $trimmed }
    }

    $owner=_PlayerEvidenceOwner $SharedState $key
    if($Attempt -and ($owner.OwnerId -ne $Attempt.OwnerId -or $owner.Poll.RequestId -ne $Attempt.RequestId -or $owner.Poll.Result -ne 'pending')){return}
    if($Attempt.PlayerRequest -and ![object]::ReferenceEquals($SharedState.PlayersRequests[$key],$Attempt.PlayerRequest)){return}
    if($Attempt -and ($Attempt.Started -isnot [datetime] -or $Attempt.Started -gt (Get-Date) -or ((Get-Date)-$Attempt.Started).TotalSeconds -gt 10)){
        _PlayerPollResult $SharedState $key transport_failed $Source $Attempt
        return
    }
    if($Count -lt 0){_PlayerPollResult $SharedState $key invalid_count $Source $Attempt;return}
    $direct=$Source -in 'telnet','rcon','rest'
    if($Attempt){$RequestId=$Attempt.RequestId}
    if($RequestId -and !$Attempt){
        $request=$SharedState.PlayersRequests[$key]
        if($request.RequestId -ne $RequestId){return}
        if($request.RequestedAt -isnot [datetime] -or $request.SessionStart -ne $owner.Entry.Target.StartTime -or
           $request.RequestedAt -lt $request.SessionStart -or $request.RequestedAt -gt (Get-Date) -or ((Get-Date)-$request.RequestedAt).TotalSeconds -gt 15){return}
    }
    $owner.Receipt=$null
    $SharedState.LatestPlayerObservedAt.Remove($key)
    try{
        $resolvedCount = [Math]::Max([int]$Count, @($safeNames).Count)
        $SharedState.LatestPlayers[$key] = @($safeNames)
        $SharedState.LatestPlayerCounts[$key] = $resolvedCount
        $at=Get-Date
        if($resolvedCount -gt 0){$owner.LastPositive=$at}
        $SharedState.LatestPlayerObservedAt[$key]=$at
        $owner.Receipt=@{At=$at;Count=$resolvedCount;Source=$Source;RequestId=$RequestId;ObservationId=$(if($RequestId){$RequestId}else{[guid]::NewGuid().ToString('N')});Correlation=$(if($direct){'direct'}elseif($RequestId){'request_window'}else{'unknown'})}
        _PlayerPollResult $SharedState $key success $Source $Attempt
    }catch{_PlayerPollResult $SharedState $key publication_failed $Source $Attempt;throw}
}

function Set-LatestPlayersSnapshot {
    param(
        [string]$Prefix,
        [string[]]$Names = @(),
        [int]$Count = 0,
        [hashtable]$SharedState = $script:State,
        [string]$RequestId
    )

    $snapshotSpan=[Ecc.Diagnostics]::Begin('players:snapshot', 'ServerManager.psm1:Set-LatestPlayersSnapshot', $null)
    try{
        [Ecc.Diagnostics]::Profile($Prefix)
        _SetLatestPlayersSnapshot -Prefix $Prefix -Names @($Names) -Count $Count -SharedState $SharedState -RequestId $RequestId
        if($snapshotSpan){$snapshotSpan.Outcome='calls_returned'}
    }catch{
        # Names may already have changed before count or timestamp failed.
        # Preserve the thrown error and leave the caller's fallback in charge.
        if($snapshotSpan){
            $cause=$_.Exception.GetBaseException()
            try{[Ecc.Diagnostics]::Error($snapshotSpan,$cause.GetType().FullName,$null)}catch{}
            $snapshotSpan.Outcome=if($cause -is [OperationCanceledException]){'cancelled'}else{'exception'}
        }
        throw
    }finally{[Ecc.Diagnostics]::End($snapshotSpan)}
}

function _Trace7DaysToDieDebug {
    param(
        [string]$Prefix,
        [string]$Message
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or [string]::IsNullOrWhiteSpace($Message)) { return }
    try {
        if ($Prefix.ToUpperInvariant() -ne 'DZ') { return }
    } catch { return }

    try { _Log "[7DTDDBG][$Prefix] $Message" -Level DEBUG } catch { }
}

function _SyncPlayerActivityFromSnapshot {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState,
        [int]$Count = 0
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return }
    $activitySpan=[Ecc.Diagnostics]::Begin('players:activity', 'ServerManager.psm1:_SyncPlayerActivityFromSnapshot', $null)
    try {
        [Ecc.Diagnostics]::Profile($Prefix)
        $activity = _UpdatePlayerActivityState -Prefix $Prefix -Profile $Profile -SharedState $SharedState
        if ($null -eq $activity) {
            if($activitySpan){$activitySpan.Outcome='unavailable'}
            return
        }
        # Never promote an unverified count or refresh its timestamp here.
        if(!$activity.DetectionAvailable){if($activitySpan){$activitySpan.Outcome='unavailable'};return}
        if($activitySpan){$activitySpan.Outcome='calls_returned'}
    }catch{
        # Activity is a best-effort projection. Keep the snapshot and allow
        # later work to proceed even after only some activity fields changed.
        if($activitySpan){
            try{[Ecc.Diagnostics]::Error($activitySpan,$_.Exception.GetBaseException().GetType().FullName,$null)}catch{}
            $activitySpan.Outcome='partial'
        }
    }finally{[Ecc.Diagnostics]::End($activitySpan)}
}

function _GetInGameAnnouncementTransport {
    param([hashtable]$Profile)

    if (-not $Profile) { return '' }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft')      { return 'stdin' }
    if (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie')     { return 'telnet' }
    if (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid') { return 'stdin' }
    if (_TestProfileGame -Profile $Profile -KnownGame 'Palworld')       { return 'stdin' }

    return ''
}

function _GetInGameAnnouncementMessage {
    param(
        [hashtable]$Profile,
        [ValidateSet('save','shutdown','restart')]
        [string]$Kind,
        [int]$Seconds = 0
    )

    if (-not $Profile) { return '' }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft') {
        switch ($Kind) {
            'save'     { return '[ECC NOTICE] Compliance requires a world save. Please continue mining in an orderly fashion.' }
            'shutdown' {
                if ($Seconds -eq 30) { return '[ECC NOTICE] Corporate has ordered this realm closed in 30 seconds. Please secure your belongings.' }
                return "[ECC NOTICE] Server shutdown in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
            'restart'  {
                if ($Seconds -eq 30) { return '[ECC NOTICE] Corporate maintenance begins in 30 seconds. Reality will resume shortly.' }
                return "[ECC NOTICE] Server restart in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
        }
    }

    if (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') {
        switch ($Kind) {
            'save'     { return '[ECC NOTICE] Management has requested a world save. Save starting now.' }
            'shutdown' {
                if ($Seconds -eq 30) { return '[ECC NOTICE] This sector will be closed in 30 seconds by order of management. Please conclude all screaming.' }
                return "[ECC NOTICE] Server shutdown in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
            'restart'  {
                if ($Seconds -eq 30) { return '[ECC NOTICE] Upper management has approved a wasteland reset in 30 seconds.' }
                return "[ECC NOTICE] Server restart in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
        }
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') {
        switch ($Kind) {
            'save'     { return '[ECC NOTICE] Administrative preservation of company assets is now in progress.' }
            'shutdown' {
                if ($Seconds -eq 30) { return '[ECC NOTICE] This facility will close in 30 seconds by executive order.' }
                return "[ECC NOTICE] Server shutdown in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
            'restart'  {
                if ($Seconds -eq 30) { return '[ECC NOTICE] Mandatory facility restart in 30 seconds. Please remain employable.' }
                return "[ECC NOTICE] Server restart in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
        }
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid') {
        switch ($Kind) {
            'save'     { return '[ECC NOTICE] Records update in progress. Please try not to perish during archival operations.' }
            'shutdown' {
                if ($Seconds -eq 30) { return '[ECC NOTICE] This county will be closed in 30 seconds by corporate instruction.' }
                return "[ECC NOTICE] Server shutdown in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
            'restart'  {
                if ($Seconds -eq 30) { return '[ECC NOTICE] Mandatory server restart in 30 seconds. Further panic is not required.' }
                return "[ECC NOTICE] Server restart in $Seconds second$(if ($Seconds -ne 1) { 's' } else { '' })."
            }
        }
    }

    return ''
}

function _ShouldSendInGameAnnouncement {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $Profile -or -not $SharedState) { return $false }
    if ([string]::IsNullOrWhiteSpace((_GetInGameAnnouncementTransport -Profile $Profile))) { return $false }

    $key = $Prefix.ToUpperInvariant()
    if (-not $SharedState.ContainsKey('RunningServers') -or -not $SharedState.RunningServers.ContainsKey($key)) { return $false }

    # The worker already verified this roster for automatic shutdown. A second list
    # reply during the save wait would invalidate that check. Recheck before stop.
    $entry=$SharedState.RunningServers[$key]
    if($SharedState.DesktopTrackLaunch -and $Profile.KnownGame -eq 'Minecraft' -and $entry.DesktopAutomaticGuard){
        $guard=$entry.DesktopAutomaticGuard
        $roster=$entry.DesktopRoster
        return [bool]($roster -and [object]::ReferenceEquals($guard.Roster,$roster) -and
            $guard.Identity -and $guard.Identity -ceq $entry.DesktopGameIdentity -and $guard.Identity -ceq $roster.gameIdentity -and
            $guard.Observed -eq $roster.Observed -and $guard.Count -eq $roster.Count -and $guard.Count -gt 0)
    }

    try {
        $activity = _UpdatePlayerActivityState -Prefix $key -Profile $Profile -SharedState $SharedState
        if ($activity -and $activity.DetectionAvailable) {
            return ([int]$activity.CurrentCount -gt 0)
        }
    } catch { }

    return $false
}

function _SendInGameAnnouncement {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [ValidateSet('save','shutdown','restart')]
        [string]$Kind,
        [int]$Seconds = 0
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $Profile) { return $false }

    $key = $Prefix.ToUpperInvariant()
    $message = _GetInGameAnnouncementMessage -Profile $Profile -Kind $Kind -Seconds $Seconds
    if ([string]::IsNullOrWhiteSpace($message)) { return $false }

    $transport = _GetInGameAnnouncementTransport -Profile $Profile
    if ([string]::IsNullOrWhiteSpace($transport)) { return $false }

    $safeMessage = $message.Replace('"', "'")
    $command = ''

    if (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft') {
        $command = "say $safeMessage"
    } elseif (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') {
        $command = "say `"$safeMessage`""
    } elseif (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') {
        $command = "broadcast $safeMessage"
    } elseif (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid') {
        $command = "servermsg `"$safeMessage`""
    }

    if ([string]::IsNullOrWhiteSpace($command)) { return $false }

    $ok = $false
    switch ($transport) {
        'stdin' {
            try { $ok = [bool](Send-ServerStdin -Prefix $key -Command $command) } catch { $ok = $false }
        }
        'telnet' {
            $telnetHost = if ($null -ne $Profile.TelnetHost -and "$($Profile.TelnetHost)".Trim() -ne '') { "$($Profile.TelnetHost)".Trim() } else { '127.0.0.1' }
            $telnetPort = if ($null -ne $Profile.TelnetPort) { [int]$Profile.TelnetPort } else { 8081 }
            $telnetPass = if ($null -ne $Profile.TelnetPassword) { "$($Profile.TelnetPassword)".Trim() } else { '' }
            if ([string]::IsNullOrWhiteSpace($telnetPass)) {
                _Log "[$($Profile.GameName)] In-game announcement skipped because telnet is not configured." -Level WARN
                return $false
            }
            try {
                $telnetResult = Invoke-TelnetCommand -Host $telnetHost -Port $telnetPort -Password $telnetPass -Command $command
                $ok = [bool]($telnetResult -and $telnetResult.Success)
            } catch {
                $ok = $false
            }
        }
    }

    if ($ok) {
        _Log "[$($Profile.GameName)] In-game $Kind announcement sent: $safeMessage"
    } else {
        _Log "[$($Profile.GameName)] In-game $Kind announcement failed: $safeMessage" -Level WARN
    }

    return $ok
}

function _InvokeInGameAnnouncementCountdown {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [ValidateSet('shutdown','restart')]
        [string]$Kind,
        [hashtable]$SharedState = $script:State,
        $ExpectedAutomaticEntry
    )

    if (-not (_ShouldSendInGameAnnouncement -Prefix $Prefix -Profile $Profile -SharedState $SharedState)) {
        return $false
    }

    $key = $Prefix.ToUpperInvariant()
    $thresholds = @(30, 20, 10, 5, 4, 3, 2, 1)

    for ($i = 0; $i -lt $thresholds.Count; $i++) {
        if (-not $SharedState -or -not $SharedState.ContainsKey('RunningServers') -or -not $SharedState.RunningServers.ContainsKey($key)) {
            return $false
        }

        $seconds = [int]$thresholds[$i]
        if($ExpectedAutomaticEntry -and !(_TestAutomaticServerOwner $SharedState $key $Profile $ExpectedAutomaticEntry)){return $false}
        $sent=_SendInGameAnnouncement -Prefix $key -Profile $Profile -Kind $Kind -Seconds $seconds
        if($ExpectedAutomaticEntry -and $sent -ne $true){return $false}

        $sleepSeconds = if ($i -lt ($thresholds.Count - 1)) {
            [int]($thresholds[$i] - $thresholds[$i + 1])
        } else {
            1
        }

        if ($sleepSeconds -gt 0) {
            Start-Sleep -Seconds $sleepSeconds
        }
    }

    return $true
}

function _Parse7DaysToDiePlayersResponse {
    param([string]$ResponseText)

    $result = [ordered]@{
        Available = $false
        Count     = 0
        Names     = @()
        Note      = ''
    }

    if ([string]::IsNullOrWhiteSpace($ResponseText)) {
        $result.Note = 'No telnet response text was returned.'
        return $result
    }

    $lines = @($ResponseText -split "(`r`n|`n|`r)" | ForEach-Object { "$_".Trim() } | Where-Object { $_ -ne '' })
    if (-not $lines -or $lines.Count -eq 0) {
        $result.Note = 'No non-empty telnet response lines were available.'
        return $result
    }

    $names = New-Object 'System.Collections.Generic.List[string]'
    $countKnown = $false
    $countValue = 0
    $unrecognized = $false

    foreach ($line in $lines) {
        $normalizedLine = [string]$line
        if ($normalizedLine -match '^\[TELNET\]\s*(.+)$') {
            $normalizedLine = $Matches[1].Trim()
        }
        if ($normalizedLine -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\s+\S+\s+\w+\s+(.*)$') {
            $normalizedLine = $Matches[1].Trim()
        }
        if ([string]::IsNullOrWhiteSpace($normalizedLine)) { continue }

        if ($normalizedLine -match '^(?:>\s*)?(?:listplayers|lp)$'){continue}
        # Chat, permission errors and partial counts are not roster headers.
        if ($normalizedLine -match '^total of\s+([0-9]+)\s+in the game\.?$' -or
            $normalizedLine -match '^players?\s+online\s*:\s*([0-9]+)\.?$' -or
            $normalizedLine -match '^(?:no players|no one|0 players)(?: online)?\.?$') {
            if($countKnown){return $result}
            $countKnown = $true
            if($Matches[1] -and ![int]::TryParse($Matches[1],[ref]$countValue)){return $result}
            continue
        }

        if ($normalizedLine -match '(?i)\bname\s*=\s*([^,|]+)') {
            $name = $Matches[1].Trim()
            if ($name -and $names -notcontains $name) { $names.Add($name) | Out-Null }
            continue
        }

        if ($normalizedLine -match '(?i)\bid\s*=\s*\d+\s*,\s*(?:"([^"]+)"|([^,]+?))\s*(?:,|$)') {
            $name = ''
            if (-not [string]::IsNullOrWhiteSpace($Matches[1])) {
                $name = $Matches[1].Trim()
            } elseif (-not [string]::IsNullOrWhiteSpace($Matches[2])) {
                $name = $Matches[2].Trim()
            }
            if ($name -and $names -notcontains $name) { $names.Add($name) | Out-Null }
            continue
        }

        if ($normalizedLine -match '^\s*\d+\.\s+([A-Za-z0-9 _\-\.\[\]]+?)\s*(?:\(|$)') {
            $name = $Matches[1].Trim()
            if ($name -and $names -notcontains $name) { $names.Add($name) | Out-Null }
            continue
        }

        if ($normalizedLine -match '^\s*\d+\s*[:\-]\s*([A-Za-z0-9 _\-\.\[\]]+?)\s*$') {
            $name = $Matches[1].Trim()
            if ($name -and $names -notcontains $name) { $names.Add($name) | Out-Null }
            continue
        }
        $unrecognized=$true
    }

    if($countKnown -and $countValue -eq 0 -and ($names.Count -or $unrecognized)){return $result}
    if ($countKnown -or $names.Count -gt 0) {
        $result.Available = $true
        $result.Names = @($names)
        $result.Count = if ($countKnown) { [Math]::Max($countValue, $names.Count) } else { $names.Count }
        $result.Note = 'Player count observed from 7 Days to Die telnet output.'
    } else {
        $result.Note = '7 Days to Die telnet output did not include a recognizable player list yet.'
    }

    return $result
}

function _Parse7DaysToDiePlayersLogText {
    param([string]$Text)

    $result = [ordered]@{
        Available = $false
        Count     = 0
        Names     = @()
        Note      = ''
    }

    if ([string]::IsNullOrWhiteSpace($Text)) {
        $result.Note = 'No 7 Days to Die log text was available.'
        return $result
    }

    $lines = @($Text -split "(`r`n|`n|`r)")
    $startIndex = 0
    for ($i = ($lines.Count - 1); $i -ge 0; $i--) {
        $line = ([string]$lines[$i]).Trim()
        if ($line -match "(?i)executing command 'listplayers'" -or $line -match '(?i)\[TELNET\].*\blistplayers\b') {
            $startIndex = $i
            break
        }
    }

    $segment = @()
    for ($i = $startIndex; $i -lt $lines.Count; $i++) {
        $line = ([string]$lines[$i]).Trim()
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $segment += $line
    }

    if (@($segment).Count -eq 0) {
        $result.Note = 'Recent 7 Days to Die logs did not include a listplayers segment yet.'
        return $result
    }

    $parsed = _Parse7DaysToDiePlayersResponse -ResponseText ($segment -join [Environment]::NewLine)
    if ($parsed.Available) {
        $parsed.Note = 'Player count observed from 7 Days to Die log output.'
        return $parsed
    }

    $generic = _ParseGenericPlayersText -Text ($segment -join [Environment]::NewLine)
    if ($generic.Available) {
        $generic.Note = 'Player count observed from parsed 7 Days to Die log text.'
        return $generic
    }

    $recentRoster = [ordered]@{}
    $playerCount = $null
    foreach ($lineRaw in $lines) {
        $line = ([string]$lineRaw).Trim()
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        if ($line -match "(?i)GMSG:\s+Player\s+'([^']+)'\s+joined the game") {
            $name = [string]$Matches[1].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $nameKey = $name.ToLowerInvariant()
                $recentRoster[$nameKey] = $name
            }
            continue
        }

        if ($line -match "(?i)PlayerSpawnedInWorld.*PlayerName='([^']+)'") {
            $name = [string]$Matches[1].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $nameKey = $name.ToLowerInvariant()
                $recentRoster[$nameKey] = $name
            }
            continue
        }

        if ($line -match "(?i)Player\s+(.+?)\s+disconnected after\b") {
            $name = [string]$Matches[1].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $nameKey = $name.ToLowerInvariant()
                if ($recentRoster.Contains($nameKey)) {
                    $recentRoster.Remove($nameKey) | Out-Null
                }
            }
            continue
        }

        if ($line -match "(?i)GMSG:\s+Player\s+'([^']+)'\s+left the game") {
            $name = [string]$Matches[1].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $nameKey = $name.ToLowerInvariant()
                if ($recentRoster.Contains($nameKey)) {
                    $recentRoster.Remove($nameKey) | Out-Null
                }
            }
            continue
        }

        if ($line -match "(?i)Player disconnected:.*PlayerName='([^']+)'") {
            $name = [string]$Matches[1].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $nameKey = $name.ToLowerInvariant()
                if ($recentRoster.Contains($nameKey)) {
                    $recentRoster.Remove($nameKey) | Out-Null
                }
            }
            continue
        }

        if ($line -match '\bPly:\s*(\d+)\b') {
            try { $playerCount = [int]$Matches[1] } catch { return $result }
            if ($playerCount -le 0) {
                $recentRoster.Clear()
            }
            continue
        }
    }

    $recentNames = @($recentRoster.Values)
    if ($null -ne $playerCount -or @($recentNames).Count -gt 0) {
        $result.Available = $true
        $result.Names = @($recentNames)
        if ($null -eq $playerCount) {
            $result.Count = @($recentNames).Count
        } else {
            $result.Count = [Math]::Max([int]$playerCount, @($recentNames).Count)
        }
        $result.Note = 'Player count observed from 7 Days to Die join/activity log lines.'
        return $result
    }

    $result.Note = 'Recent 7 Days to Die logs did not include a recognizable player roster yet.'
    return $result
}

function _ParseGenericPlayersText {
    param([string]$Text)

    $result = [ordered]@{
        Available = $false
        Count     = 0
        Names     = @()
        Note      = ''
    }

    if ([string]::IsNullOrWhiteSpace($Text)) {
        $result.Note = 'No player text was available.'
        return $result
    }

    $names = New-Object 'System.Collections.Generic.List[string]'
    $seen = @{}
    $countKnown = $false
    $countValue = 0

    $quotedMatches = [regex]::Matches($Text, '"([^"]+)"')
    foreach ($match in $quotedMatches) {
        $name = $match.Groups[1].Value.Trim()
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $key = $name.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $names.Add($name) | Out-Null
        }
    }

    $lines = @($Text -split "(`r`n|`n|`r)")
    $captureDashNames = $false
    foreach ($lineRaw in $lines) {
        $line = $lineRaw.Trim()
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        if ($line -match '(?i)\bno players\b|\bno one online\b|\b0 players\b') {
            $countKnown = $true
            $countValue = 0
        }
        if ($line -match '(?i)\b(\d+)\s+players?\s+online\b') {
            $countKnown = $true
            if(![int]::TryParse($Matches[1],[ref]$countValue)){return $result}
        }
        if ($line -match '(?i)\bthere are\s+(\d+)\s+of a max of\s+(\d+)\s+players?\s+online\b') {
            $countKnown = $true
            if(![int]::TryParse($Matches[1],[ref]$countValue)){return $result}
        }

        if ($captureDashNames) {
            if ($line -match '^\s*-\s*(.+?)\s*$') {
                $name = $Matches[1].Trim()
                if (-not [string]::IsNullOrWhiteSpace($name)) {
                    $key = $name.ToLowerInvariant()
                    if (-not $seen.ContainsKey($key)) {
                        $seen[$key] = $true
                        $names.Add($name) | Out-Null
                    }
                }
                continue
            }

            if ($line -notmatch '^\[' -and $line -notmatch '^(?i:players?\s+)') {
                $captureDashNames = $false
            }
        }

        if ($line -match '(?i)players\s+connected\s*\((\d+)\)\s*:\s*$') {
            $captureDashNames = $true
            $countKnown = $true
            if(![int]::TryParse($Matches[1],[ref]$countValue)){return $result}
            continue
        }

        if ($line -match '(?i)players?.*?:\s*(.+)$') {
            foreach ($part in ($Matches[1] -split ',')) {
                $name = $part.Trim(" `t[](){}")
                if ([string]::IsNullOrWhiteSpace($name)) { continue }
                $key = $name.ToLowerInvariant()
                if (-not $seen.ContainsKey($key)) {
                    $seen[$key] = $true
                    $names.Add($name) | Out-Null
                }
            }
        }
    }

    if ($names.Count -gt 0 -or $countKnown) {
        $result.Available = $true
        $result.Names = @($names)
        $result.Count = if ($countKnown) { [Math]::Max($countValue, $names.Count) } else { $names.Count }
        $result.Note = 'Player list observed from parsed command/log text.'
    } else {
        $result.Note = 'Player list text did not include a recognizable roster yet.'
    }

    return $result
}

function _ParseMinecraftPlayersText {
    param([string]$Text)

    $result = [ordered]@{
        Available = $false
        Count     = 0
        Names     = @()
        Note      = 'Minecraft did not return a complete list response.'
    }
    # Match one complete response only. A denial, chat line, duplicate
    # summary or partially returned list must never confirm an empty server.
    if ([string]::IsNullOrWhiteSpace($Text)) {return $result}
    $line=$Text.Trim()
    if ($line.Length -gt 8192 -or $line -match '[\r\n]' -or
        $line -notmatch '^(?:\[[\d:./ -]+\]\s*)?(?:\[(?:Server thread/)?INFO\]\s*:?\s*)?(?:\[minecraft/MinecraftServer\]:\s*)?There are (\d+) of a max of (\d+) players? online:\s*(.*)$') {return $result}
    $count=0
    $maximum=0
    $list=$Matches[3].Trim()
    if (![int]::TryParse($Matches[1],[ref]$count) -or ![int]::TryParse($Matches[2],[ref]$maximum) -or
        $maximum -le 0 -or $count -gt $maximum) {return $result}
    $names = New-Object 'System.Collections.Generic.List[string]'
    $seen = @{}
    if ($list) {
        foreach ($part in ($list -split ',')) {
            $name=$part.Trim()
            if ($name -notmatch '^[A-Za-z0-9_]{1,16}$' -or $seen.ContainsKey($name)) {return $result}
            $seen[$name]=$true
            $names.Add($name)
        }
    }
    if ($names.Count -ne $count) {return $result}
    $result.Available=$true
    $result.Count=$count
    $result.Names=$names.ToArray()
    $result.Note='Player count observed from the Minecraft list response.'
    return $result
}

function _ParseHytaleWhoText {
    param([string]$Text)

    $result = [ordered]@{
        Available = $false
        Count     = 0
        Names     = @()
        Note      = ''
    }

    if ([string]::IsNullOrWhiteSpace($Text)) {
        $result.Note = 'No Hytale who text was available.'
        return $result
    }

    $lines = $Text -split '\r\n|\n|\r'
    $lastWhoIndex = -1
    $command='^(?:\[\d{4}/\d{2}/\d{2}\s+\d{2}:\d{2}:\d{2}\s+INFO\]\s*)?\[CommandManager\]\s+Console executed command:\s*'
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i].Trim() -match ($command+'who$')) {
            if ($lastWhoIndex -ge 0) {
                $result.Note='Overlapping Hytale who replies. Refresh the roster.'
                return $result
            }
            $lastWhoIndex=$i
        }
    }
    if ($lastWhoIndex -lt 0) {
        $result.Note = 'No Hytale who marker. Check STDIN and the active server log.'
        return $result
    }

    # Count each world independently. A malformed or truncated second world
    # must invalidate an earlier empty world, even when totals happen to agree.
    $result.Note='Incomplete Hytale who reply. Check the world counts in Live Logs.'
    $names = New-Object 'System.Collections.Generic.List[string]'
    $seen = @{}
    $worlds = @{}
    for ($i = $lastWhoIndex + 1; $i -lt $lines.Count; $i++) {
        $line=$lines[$i].Trim()
        if (!$line) {continue}
        # Only explicit world rows belong to a reply. A timestamp alone does
        # not make a second command, join or partial world safe to skip.
        if ($line -notmatch '^([\p{L}\p{N}_.-][\p{L}\p{N}_. -]{0,127}?)\s*\(\s*([0-9]{1,6})\s*\)\s*:\s*(:?)\s*(.*)$') {return $result}
        $world=$Matches[1].Trim()
        $expected=[int]$Matches[2]
        $roster=$Matches[4].Trim()
        if ($worlds.ContainsKey($world)) {return $result}
        $worlds[$world]=$true
        if (!$expected) {
            if ($roster -notmatch '^(?:\(empty\)|empty)$') {return $result}
            continue
        }
        $parts=$roster -split ','
        if ($parts.Count -ne $expected) {return $result}
        foreach ($part in $parts) {
            $name=$part.Trim()
            # Hytale can echo the same account in parentheses after its name.
            if ($name -cmatch '^([\p{L}\p{N}_.-]{1,64})\s+\(\1\)$') {$name=$Matches[1]}
            if ($name -notmatch '^[\p{L}\p{N}_.-]{1,64}$' -or $seen.ContainsKey($name)) {return $result}
            $seen[$name]=$true
            $names.Add($name)
        }
    }
    if ($worlds.Count) {
        $result.Available=$true
        $result.Names=$names.ToArray()
        $result.Count=$names.Count
        $result.Note='Player count observed from Hytale who output.'
    }
    return $result
}

function _ResolveProfileLogPath {
    param(
        [hashtable]$Profile,
        [string]$Prefix = ''
    )

    if (-not $Profile) { return '' }

    $folderPath = ''
    try { $folderPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.FolderPath '')) } catch { $folderPath = (_CoalesceStr $Profile.FolderPath '') }
    $serverLogPath = ''
    try { $serverLogPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.ServerLogPath '')) } catch { $serverLogPath = (_CoalesceStr $Profile.ServerLogPath '') }
    $serverLogSubDir = _CoalesceStr $Profile.ServerLogSubDir ''
    $serverLogFile = _CoalesceStr $Profile.ServerLogFile ''

    if (-not [string]::IsNullOrWhiteSpace($serverLogPath) -and $serverLogPath.IndexOfAny(@('*','?')) -lt 0 -and (Test-Path -LiteralPath $serverLogPath)) {
        return $serverLogPath
    }

    $searchRoot = ''
    if (-not [string]::IsNullOrWhiteSpace($serverLogSubDir) -and -not [string]::IsNullOrWhiteSpace($folderPath)) {
        $searchRoot = Join-Path $folderPath $serverLogSubDir
    } elseif (-not [string]::IsNullOrWhiteSpace($serverLogPath)) {
        try { $searchRoot = Split-Path -Path $serverLogPath -Parent } catch { $searchRoot = '' }
    }

    $pattern = ''
    if (-not [string]::IsNullOrWhiteSpace($serverLogFile)) {
        $pattern = $serverLogFile
    } elseif (-not [string]::IsNullOrWhiteSpace($serverLogPath)) {
        try { $pattern = Split-Path -Path $serverLogPath -Leaf } catch { $pattern = '' }
    }

    if ([string]::IsNullOrWhiteSpace($searchRoot) -or -not (Test-Path -LiteralPath $searchRoot)) { return '' }

    if (-not [string]::IsNullOrWhiteSpace($pattern)) {
        if ($pattern.IndexOfAny(@('*','?')) -ge 0) {
            $match = Get-ChildItem -LiteralPath $searchRoot -Filter $pattern -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($match) { return $match.FullName }
        } else {
            $candidate = Join-Path $searchRoot $pattern
            if (Test-Path -LiteralPath $candidate) { return $candidate }
        }
    }

    $fallback = Get-ChildItem -LiteralPath $searchRoot -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($fallback) { return $fallback.FullName }
    return ''
}

function _ReadRecentProfileLogText {
    param(
        [hashtable]$Profile,
        [string]$Prefix = '',
        [int]$TailLines = 120,
        [ref]$ReadStatus
    )

    try {
        $path = _ResolveProfileLogPath -Profile $Profile -Prefix $Prefix
        if ([string]::IsNullOrWhiteSpace($path) -or -not (Test-Path -LiteralPath $path -ErrorAction Stop)) {
            if($ReadStatus){$ReadStatus.Value='missing'}
            return ''
        }
        $text=@(Get-Content -LiteralPath $path -Tail $TailLines -ErrorAction Stop) -join [Environment]::NewLine
        if($ReadStatus){$ReadStatus.Value=if([string]::IsNullOrWhiteSpace($text)){'empty'}else{'unmatched'}}
        return $text
    } catch {
        if($ReadStatus){$ReadStatus.Value='read_failed'}
        return ''
    }
}

function _Refresh7DaysToDiePlayers {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState,
        [switch]$Force
    )

    if (-not $Profile -or -not $SharedState) { return $false }
    if (-not (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie')) { return $false }

    $key = $Prefix.ToUpperInvariant()
    Initialize-ServerManager -SharedState $SharedState

    if (-not $SharedState.RunningServers.ContainsKey($key)) { return $false }

    $telnetPass = if ($null -ne $Profile.TelnetPassword) { "$($Profile.TelnetPassword)" } else { '' }
    $telnetPort = if ($null -ne $Profile.TelnetPort) { [int]$Profile.TelnetPort } else { 8081 }
    $telnetHost = if ($null -ne $Profile.TelnetHost -and "$($Profile.TelnetHost)".Trim() -ne '') { "$($Profile.TelnetHost)".Trim() } else { '127.0.0.1' }
    if ([string]::IsNullOrWhiteSpace($telnetPass) -or $telnetPort -le 0) {
        _Trace7DaysToDieDebug -Prefix $key -Message ("poll skipped reason=missing-telnet-config host={0} port={1} hasPassword={2}" -f $telnetHost, $telnetPort, $(-not [string]::IsNullOrWhiteSpace($telnetPass)))
        return $false
    }

    $now = Get-Date
    $startupAt = $null
    try {
        if ($SharedState.RunningServers.ContainsKey($key) -and $SharedState.RunningServers[$key].StartTime) {
            $startupAt = [datetime]$SharedState.RunningServers[$key].StartTime
        }
    } catch { $startupAt = $null }
    $pollState = $null
    if ($SharedState.PlayerQueryState.ContainsKey($key)) {
        $pollState = $SharedState.PlayerQueryState[$key]
    }
    if ($null -eq $pollState) {
        $pollState = [ordered]@{
            LastAttemptAt = $null
            LastSuccessAt = $null
            Source        = ''
            Note          = ''
        }
        $SharedState.PlayerQueryState[$key] = $pollState
    }

    $refreshIntervalSeconds = 25
    if (-not $Force -and $pollState.LastAttemptAt) {
        try {
            if (($now - [datetime]$pollState.LastAttemptAt).TotalSeconds -lt $refreshIntervalSeconds) {
                _Trace7DaysToDieDebug -Prefix $key -Message ("poll skipped reason=throttled secondsSinceLastAttempt={0} refreshIntervalSeconds={1}" -f `
                    [Math]::Round(($now - [datetime]$pollState.LastAttemptAt).TotalSeconds, 1), $refreshIntervalSeconds)
                $priorPoll=(_PlayerEvidenceOwner $SharedState $key).Poll
                if($priorPoll){$priorPoll.Throttled=$true}
                return $false
            }
        } catch { }
    }

    $pollState.LastAttemptAt = $now
    $attempt=_StartPlayerPoll $SharedState $key telnet
    _Trace7DaysToDieDebug -Prefix $key -Message ("poll begin host={0} port={1} force={2}" -f $telnetHost, $telnetPort, $Force.IsPresent)
    try{
    $t = Invoke-TelnetCommand -Host $telnetHost -Port $telnetPort -Password $telnetPass -Command 'listplayers' -TimeoutMs 5000 -RequireLogin
    }catch{_PlayerPollResult $SharedState $key transport_failed telnet $attempt;throw}
    if (-not $t.Success) {
        _PlayerPollResult $SharedState $key transport_failed telnet $attempt
        $pollState.Source = '7DaysToDieTelnet'
        $pollState.Note='7 Days to Die telnet player query failed.'
        _Trace7DaysToDieDebug -Prefix $key -Message ("poll failed source=telnet error={0}" -f $pollState.Note)
        return $false
    }

    $responseLength = 0
    try {
        $responseLength = ([string]$t.Response).Length
    } catch { $responseLength = 0 }
    _Trace7DaysToDieDebug -Prefix $key -Message ("poll telnet-success responseLength={0}" -f $responseLength)
    $parsed = _Parse7DaysToDiePlayersResponse -ResponseText $t.Response
    $usedLogFallback = $false
    if (-not $parsed.Available) {
        _PlayerPollResult $SharedState $key parse_failed telnet $attempt
    $readStatus='read_failed'
        $recentLogText = _ReadRecentProfileLogText -Profile $Profile -Prefix $key -TailLines 200 -ReadStatus ([ref]$readStatus)
    _PlayerPollResult $SharedState $key $readStatus seven_log $attempt
        $logParsed = _Parse7DaysToDiePlayersLogText -Text $recentLogText
        if ($logParsed.Available) {
            $parsed = $logParsed
            $usedLogFallback = $true
        }
    }
    $pollState.Source = '7DaysToDieTelnet'
    $pollState.Note = $parsed.Note
    _Trace7DaysToDieDebug -Prefix $key -Message ("poll parsed available={0} count={1} names={2} usedLogFallback={3} note={4}" -f `
        $parsed.Available, $parsed.Count, @($parsed.Names).Count, $usedLogFallback, $parsed.Note)
    if (-not $parsed.Available -or $usedLogFallback) { return $false }

    _SetLatestPlayersSnapshot -Prefix $key -Names @($parsed.Names) -Count ([int]$parsed.Count) -SharedState $SharedState -Source telnet -Attempt $attempt
    $published=_PlayerEvidenceOwner $SharedState $key
    if($published.Poll.Result -ne 'success' -or $published.Poll.RequestId -ne $attempt.RequestId -or $published.Receipt.RequestId -ne $attempt.RequestId){return $false}
    _Trace7DaysToDieDebug -Prefix $key -Message ("poll cached count={0} names={1}" -f [Math]::Max(0, [int]$parsed.Count), @($parsed.Names).Count)
    try { _MaybePromoteJoinableFromCommandResponse -Prefix $key -Signal '7dtd-listplayers' -SharedState $SharedState } catch { }
    $pollState.LastSuccessAt = $now
    return $true
}

function _RefreshHytalePlayers {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState,
        [switch]$Force
    )

    if (-not $Profile -or -not $SharedState) { return $false }
    if (-not (_TestProfileGame -Profile $Profile -KnownGame 'Hytale')) { return $false }

    $key = $Prefix.ToUpperInvariant()
    Initialize-ServerManager -SharedState $SharedState

    if (-not $SharedState.RunningServers.ContainsKey($key)) { return $false }

    $now = Get-Date
    $pollState = $null
    if ($SharedState.PlayerQueryState.ContainsKey($key)) {
        $pollState = $SharedState.PlayerQueryState[$key]
    }
    $owner = _PlayerEvidenceOwner $SharedState $key
    if ($null -eq $pollState -or $pollState.OwnerId -ne $owner.OwnerId) {
        $pollState = [ordered]@{
            OwnerId       = $owner.OwnerId
            LastAttemptAt = $null
            LastSuccessAt = $null
            Source        = ''
            Note          = ''
        }
        $SharedState.PlayerQueryState[$key] = $pollState
    }

    $refreshIntervalSeconds = 25
    if (-not $Force -and $pollState.LastAttemptAt) {
        try {
            if (($now - [datetime]$pollState.LastAttemptAt).TotalSeconds -lt $refreshIntervalSeconds) {
                $priorPoll=(_PlayerEvidenceOwner $SharedState $key).Poll
                if($priorPoll){$priorPoll.Throttled=$true}
                return $false
            }
        } catch { }
    }

    $pollState.LastAttemptAt = $now
    $attempt=_StartPlayerPoll $SharedState $key hytale_log
    $sent = Send-ServerStdin -Prefix $key -Command 'who'
    if ($owner.OwnerId -ne (_PlayerEvidenceOwner $SharedState $key).OwnerId -or
        $owner.Poll.RequestId -ne $attempt.RequestId) {return $false}
    if (-not $sent) {
        _PlayerPollResult $SharedState $key transport_failed hytale_log $attempt
        $pollState.Source = 'HytaleWhoLog'
        $pollState.Note = 'Could not send the Hytale who command.'
        return $false
    }

    Start-Sleep -Milliseconds 900
    $readStatus='read_failed'
    $recentLogText = _ReadRecentProfileLogText -Profile $Profile -Prefix $key -TailLines 140 -ReadStatus ([ref]$readStatus)
    if ($owner.OwnerId -ne (_PlayerEvidenceOwner $SharedState $key).OwnerId -or
        $owner.Poll.RequestId -ne $attempt.RequestId) {return $false}
    _PlayerPollResult $SharedState $key $readStatus hytale_log $attempt
    $parsed = _ParseHytaleWhoText -Text $recentLogText
    $pollState.Source = 'HytaleWhoLog'
    # A tail may predate this request. Preserve the previous observation.
    $pollState.Note = if ($parsed.Available) {
        'Hytale who output could not be tied to this request. Player count is unconfirmed.'
    } else {$parsed.Note}
    return $false
}

function _RefreshMinecraftPlayers {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState,
        [switch]$Force
    )

    if (-not $Profile -or -not $SharedState) { return $false }
    if (-not (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft')) { return $false }

    $key = $Prefix.ToUpperInvariant()
    Initialize-ServerManager -SharedState $SharedState

    if (-not $SharedState.RunningServers.ContainsKey($key)) { return $false }

    $now = Get-Date
    $pollState = $null
    if ($SharedState.PlayerQueryState.ContainsKey($key)) {
        $pollState = $SharedState.PlayerQueryState[$key]
    }
    $owner=_PlayerEvidenceOwner $SharedState $key
    if ($null -eq $pollState -or $pollState.OwnerId -ne $owner.OwnerId) {
        $pollState = [ordered]@{
            OwnerId       = $owner.OwnerId
            LastAttemptAt = $null
            LastSuccessAt = $null
            Source        = ''
            Note          = ''
        }
        $SharedState.PlayerQueryState[$key] = $pollState
    }

    $refreshIntervalSeconds = 120
    if (-not $Force) {
        if ($startupAt) {
            try {
                if (($now - $startupAt).TotalSeconds -lt $refreshIntervalSeconds) {
                    $pollState.Source = 'MinecraftHeartbeat'
                    $pollState.Note = ("Initial Minecraft player poll deferred until server uptime reaches {0} seconds." -f $refreshIntervalSeconds)
                    return $false
                }
            } catch { }
        }

        if ($pollState.LastAttemptAt) {
            try {
                if (($now - [datetime]$pollState.LastAttemptAt).TotalSeconds -lt $refreshIntervalSeconds) {
                $priorPoll=(_PlayerEvidenceOwner $SharedState $key).Poll
                if($priorPoll){$priorPoll.Throttled=$true}
                    return $false
                }
            } catch { }
        }
    }

    $pollState.LastAttemptAt = $now
    $attempt=_StartPlayerPoll $SharedState $key rcon

    $parsed = $null
    $usedSource = ''
    $rconPass = if ($null -ne $Profile.RconPassword) { "$($Profile.RconPassword)".Trim() } else { '' }
    $rconPort = if ($null -ne $Profile.RconPort) { [int]$Profile.RconPort } else { 25575 }
    $rconHost = if ($null -ne $Profile.RconHost -and "$($Profile.RconHost)".Trim() -ne '') { "$($Profile.RconHost)".Trim() } else { '127.0.0.1' }

    if (-not [string]::IsNullOrWhiteSpace($rconPass) -and $rconPort -gt 0) {
        try{
        $r = Invoke-RconCommand -Host $rconHost -Port $rconPort -Password $rconPass -Command 'list'
        }catch{_PlayerPollResult $SharedState $key transport_failed rcon $attempt;throw}
        if ($owner.OwnerId -ne (_PlayerEvidenceOwner $SharedState $key).OwnerId -or
            $owner.Poll.RequestId -ne $attempt.RequestId -or $owner.Poll.Result -ne 'pending') {return $false}
        $usedSource = 'MinecraftRcon'
        if ($r.Success) {
            $parsed = _ParseMinecraftPlayersText -Text $r.Response
            if ($parsed.Available) {
                _SetLatestPlayersSnapshot -Prefix $key -Names @($parsed.Names) -Count ([int]$parsed.Count) -SharedState $SharedState -Source rcon -Attempt $attempt
                # A delayed response can parse correctly while the publisher
                # rejects it. Only the accepted poll can promote this launch.
                if ($owner.OwnerId -ne (_PlayerEvidenceOwner $SharedState $key).OwnerId -or
                    $owner.Poll.RequestId -ne $attempt.RequestId -or $owner.Poll.Result -ne 'success' -or
                    $owner.Receipt.RequestId -ne $attempt.RequestId) {return $false}
                _SyncPlayerActivityFromSnapshot -Prefix $key -Profile $Profile -SharedState $SharedState -Count ([int]$parsed.Count)
                Set-JoinableServerRuntimeState -Prefix $key -Force -Detail 'Minecraft server is joinable and responding to player queries.' -SharedState $SharedState
                try { _MaybePromoteJoinableFromCommandResponse -Prefix $key -Signal 'minecraft-rcon-list' -SharedState $SharedState } catch { }
                $pollState.Source = $usedSource
                $pollState.Note = $parsed.Note
                $pollState.LastSuccessAt = $now
                return $true
            }
            _PlayerPollResult $SharedState $key parse_failed rcon $attempt
            $pollState.Note = if ($r.Response) { 'Minecraft RCON responded, but no roster was parsed yet.' } else { 'Minecraft RCON responded with no player text.' }
        } else {
            _PlayerPollResult $SharedState $key transport_failed rcon $attempt
            $pollState.Note='Minecraft RCON player request failed.'
        }
    }

    $sent = Send-ServerStdin -Prefix $key -Command 'list'
    $usedSource = 'MinecraftListLog'
    if (-not $sent) {
        _PlayerPollResult $SharedState $key transport_failed minecraft_log $attempt
        $pollState.Source = if ([string]::IsNullOrWhiteSpace($usedSource)) { 'MinecraftListLog' } else { $usedSource }
        if ([string]::IsNullOrWhiteSpace($pollState.Note)) {
            $pollState.Note = 'Could not send the Minecraft list command.'
        }
        return $false
    }

    Start-Sleep -Milliseconds 900
    $readStatus='read_failed'
    $recentLogText = _ReadRecentProfileLogText -Profile $Profile -Prefix $key -TailLines 120 -ReadStatus ([ref]$readStatus)
    if ($owner.OwnerId -ne (_PlayerEvidenceOwner $SharedState $key).OwnerId -or
        $owner.Poll.RequestId -ne $attempt.RequestId) {return $false}
    _PlayerPollResult $SharedState $key $readStatus minecraft_log $attempt
    $parsed = _ParseMinecraftPlayersText -Text $recentLogText
    $pollState.Source = $usedSource
    # A parsed tail cannot establish that this command acquired a new count.
    $pollState.Note = if ($parsed.Available) {'Minecraft list output could not be tied to this request.'} else {$parsed.Note}
    return $false
}

function _RequestProjectZomboidPlayersSnapshot {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState,
        [switch]$Force
    )

    if (-not $Profile -or -not $SharedState) { return $false }
    if (-not (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid')) { return $false }

    $key = $Prefix.ToUpperInvariant()
    Initialize-ServerManager -SharedState $SharedState

    if (-not $SharedState.RunningServers.ContainsKey($key)) { return $false }
    if (-not $SharedState.ContainsKey('PlayersRequests') -or -not $SharedState.PlayersRequests) {
        $SharedState['PlayersRequests'] = [hashtable]::Synchronized(@{})
    }

    $now = Get-Date
    $pollState = $null
    if ($SharedState.PlayerQueryState.ContainsKey($key)) {
        $pollState = $SharedState.PlayerQueryState[$key]
    }
    if ($null -eq $pollState) {
        $pollState = [ordered]@{
            LastAttemptAt = $null
            LastSuccessAt = $null
            Source        = ''
            Note          = ''
        }
        $SharedState.PlayerQueryState[$key] = $pollState
    }

    $refreshIntervalSeconds = 25
    if (-not $Force -and $pollState.LastAttemptAt) {
        try {
            if (($now - [datetime]$pollState.LastAttemptAt).TotalSeconds -lt $refreshIntervalSeconds) {
                $priorPoll=(_PlayerEvidenceOwner $SharedState $key).Poll
                if($priorPoll){$priorPoll.Throttled=$true}
                return $false
            }
        } catch { }
    }

    $pollState.LastAttemptAt = $now
    $attempt=_StartPlayerPoll $SharedState $key ProjectZomboidLog
    $pollState.Source = 'ProjectZomboidPlayersCommand'
    $pollState.Note = 'Requested Project Zomboid player snapshot.'

    try {
        $SharedState.PlayersRequests[$key] = @{
            Source      = 'IdleBootstrap'
            RequestId=$attempt.RequestId
            SessionStart=$SharedState.RunningServers[$key].StartTime
            RequestedAt = $now
        }
    } catch { }

    $sent = Send-ServerStdin -Prefix $key -Command 'players'
    if (-not $sent) {
        _PlayerPollResult $SharedState $key transport_failed ProjectZomboidLog $attempt
        $pollState.Note = 'Could not send the Project Zomboid players command.'
        return $false
    }

    return $true
}

function _GetPlayerObservationCore {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState
    )

    $key = $Prefix.ToUpperInvariant()
    $snapshot = [ordered]@{
        Supported = $false
        Available = $false
        Count     = $null
        Source    = ''
        Note      = ''
    }

    if ($null -eq $Profile -or -not $SharedState) { return $snapshot }

    if (_TestProfileGame -Profile $Profile -KnownGame 'ProjectZomboid') {
        $snapshot.Supported = $true
        if ($SharedState.ContainsKey('LatestPlayers') -and $SharedState.LatestPlayers.ContainsKey($key)) {
            $snapshot.Available = $true
            $snapshot.Count = if($SharedState.LatestPlayerCounts.ContainsKey($key)){_PlayerCountValue $SharedState.LatestPlayerCounts[$key]}elseif($SharedState.LatestPlayers[$key] -is [Collections.IList]){$SharedState.LatestPlayers[$key].Count}
            $snapshot.Source = 'ProjectZomboidLog'
            $snapshot.Note = 'Player count observed from Project Zomboid player capture.'
        } else {
            $requested = _RequestProjectZomboidPlayersSnapshot -Prefix $key -Profile $Profile -SharedState $SharedState
            if ($requested) {
                $snapshot.Note = 'Requested Project Zomboid player snapshot and waiting for log capture.'
            } else {
                $snapshot.Note = 'Waiting for Project Zomboid player capture.'
            }
        }

        return $snapshot
    }

    if (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') {
        $snapshot.Supported = $true
        if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $snapshot.Available=$true
            $snapshot.Count=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
            $snapshot.Source = '7DaysToDieTelnet'
            $snapshot.Note = 'Player count observed from 7 Days to Die telnet polling.'
        } else {
            $snapshot.Note = 'Waiting for 7 Days to Die telnet player polling.'
        }
        try {
            $observedAt = $null
            if ($SharedState.ContainsKey('LatestPlayerObservedAt') -and $SharedState.LatestPlayerObservedAt -and $SharedState.LatestPlayerObservedAt.ContainsKey($key)) {
                $observedAt = [datetime]$SharedState.LatestPlayerObservedAt[$key]
            }
            $observedAgeSeconds = ''
            if ($observedAt) {
                try { $observedAgeSeconds = [int][Math]::Round(((Get-Date) - $observedAt).TotalSeconds) } catch { $observedAgeSeconds = '' }
            }
            _Trace7DaysToDieDebug -Prefix $key -Message ("snapshot supported={0} available={1} count={2} source={3} observedAgeSeconds={4} note={5}" -f `
                $snapshot.Supported, $snapshot.Available, $snapshot.Count, $(if ($snapshot.Source) { $snapshot.Source } else { '<none>' }), `
                $(if ($observedAgeSeconds -ne '') { $observedAgeSeconds } else { '<none>' }), $snapshot.Note)
        } catch { }

        return $snapshot
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Hytale') {
        $snapshot.Supported = $true
        if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $snapshot.Available=$true
            $snapshot.Count=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
            $snapshot.Source = 'HytaleWhoLog'
            $snapshot.Note = 'Player count observed from Hytale who/log polling.'
        } else {
            $snapshot.Note = 'Waiting for Hytale who/log player polling.'
        }

        return $snapshot
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Minecraft') {
        $snapshot.Supported = $true
        if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $snapshot.Available=$true
            $snapshot.Count=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
            $snapshot.Source = 'MinecraftHeartbeat'
            $snapshot.Note = 'Player count observed from Minecraft list polling.'
        } else {
            $requested = $false
            try { $requested = (_RefreshMinecraftPlayers -Prefix $key -Profile $Profile -SharedState $SharedState) } catch { $requested = $false }
            if ($requested -and $SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
            $snapshot.Available=$true
            $snapshot.Count=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
                $snapshot.Source = 'MinecraftHeartbeat'
                $snapshot.Note = 'Player count observed from Minecraft list polling.'
            } else {
                $snapshot.Note = 'Waiting for Minecraft list polling.'
            }
        }

        return $snapshot
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') {
        if ($null -eq $Profile.RestEnabled -or -not [bool]$Profile.RestEnabled) {
            $snapshot.Note = 'Palworld idle shutdown requires REST polling to be enabled.'

            return $snapshot
        }

        $snapshot.Supported = $true
        $snapshot.Source='PalworldRest'
        $snapshot.Note='Waiting for a valid Palworld roster.'
        if($SharedState.LatestPlayerCounts.ContainsKey($key)){
            $snapshot.Count=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
            $snapshot.Available=$true
            $snapshot.Note='Last observed Palworld REST roster.'
        }

        return $snapshot
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Satisfactory') {
        $sfPort = 0
        try {
            if ($null -ne $Profile.SatisfactoryApiPort) {
                [void][int]::TryParse("$($Profile.SatisfactoryApiPort)", [ref]$sfPort)
            }
        } catch { $sfPort = 0 }

        if ($sfPort -le 0) {
            $snapshot.Note = 'Satisfactory idle shutdown requires API port configuration.'

            return $snapshot
        }

        $snapshot.Supported = $true
        $sfHost  = if ($null -ne $Profile.SatisfactoryApiHost -and "$($Profile.SatisfactoryApiHost)".Trim() -ne '') { "$($Profile.SatisfactoryApiHost)".Trim() } else { '127.0.0.1' }
        $sfToken = if ($null -ne $Profile.SatisfactoryApiToken) { "$($Profile.SatisfactoryApiToken)" } else { '' }
        $cachedCount = 0
        $cachedObservedAt = $null
        $cachedNames = @()
        try {
            if ($SharedState.ContainsKey('LatestPlayerCounts') -and $SharedState.LatestPlayerCounts.ContainsKey($key)) {
                $cachedCount=_PlayerCountValue $SharedState.LatestPlayerCounts[$key]
            }
        } catch { $cachedCount = 0 }
        try {
            if ($SharedState.ContainsKey('LatestPlayers') -and $SharedState.LatestPlayers.ContainsKey($key)) {
                $cachedNames = @($SharedState.LatestPlayers[$key] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
            }
        } catch { $cachedNames = @() }
        try {
            if ($SharedState.ContainsKey('LatestPlayerObservedAt') -and $SharedState.LatestPlayerObservedAt.ContainsKey($key)) {
                $cachedObservedAt = [datetime]$SharedState.LatestPlayerObservedAt[$key]
            }
        } catch { $cachedObservedAt = $null }

        $attempt=_StartPlayerPoll $SharedState $key SatisfactoryApi
        $snapshot.RequestId=$attempt.RequestId
        $snapshot.ApiResult='transport_failed'
        $apiSession=_PlayerSessionTicks $SharedState $key
        try {
            $r = Invoke-SatisfactoryApiRequest -Host $sfHost -Port $sfPort -Token $sfToken -Function 'QueryServerState' -TimeoutMs 5000
            $currentOwner=_PlayerEvidenceOwner $SharedState $key
            if($currentOwner.Poll.RequestId -ne $attempt.RequestId -or ((Get-Date)-$attempt.Started).TotalSeconds -gt 10 -or $attempt.Started -gt (Get-Date)){
                throw 'Player query expired.'
            }
            if ($r.Success) {
                $players = 0
                $snapshot.ApiResult='invalid_count'
                $countValue = $r.Data.serverGameState.numConnectedPlayers
                if ($null -eq $countValue -or
                    -not [int]::TryParse([string]$countValue, [ref]$players) -or $players -lt 0) {
                    throw 'Satisfactory player count is unavailable.'
                }
                $apiCount = $players
                $useRecentLogFallback = $false
                if ($apiCount -le 0 -and $cachedCount -gt 0 -and $null -ne $cachedObservedAt) {
                    try {
                        $logAge=((Get-Date)-$cachedObservedAt).TotalSeconds
                        $useRecentLogFallback = ($logAge -ge 0 -and $logAge -le 180 -and $cachedObservedAt.ToUniversalTime().Ticks -ge $apiSession)
                    } catch { $useRecentLogFallback = $false }
                }

                $snapshot.ApiResult='success'
                $snapshot.AcquiredAt=Get-Date
                $snapshot.Source='SatisfactoryApi'
                $snapshot.Available = $true
                if ($useRecentLogFallback) {
                    $snapshot.Count = $cachedCount
                    $snapshot.Source = 'SatisfactoryLog'
                    $snapshot.Note = 'Recent Satisfactory join observed from server logs while API count catches up.'
                } else {
                    $snapshot.Count = $apiCount
                    $snapshot.Source = 'SatisfactoryApi'
                    $snapshot.Note = 'Player count observed from Satisfactory API.'
                }
            } else {
                $snapshot.Note = if ($r.Status -in @(401,403)) {
                    'Satisfactory API access denied. Configure a valid Satisfactory API token.'
                } elseif ([string]::IsNullOrWhiteSpace($sfToken)) {
                    'Satisfactory API unavailable; no API token is configured.'
                } else {
                    'Waiting for Satisfactory API player data.'
                }
            }
        } catch {
            $snapshot.Note = 'Satisfactory API player query failed.'
        }finally{_PlayerPollResult $SharedState $key $snapshot.ApiResult SatisfactoryApi $attempt}

        return $snapshot
    }

    $gameLabel = ''
    try { $gameLabel = [string]$Profile.GameName } catch { $gameLabel = '' }
    if ([string]::IsNullOrWhiteSpace($gameLabel)) {
        try { $gameLabel = [string]$Profile.KnownGame } catch { $gameLabel = '' }
    }
    if ([string]::IsNullOrWhiteSpace($gameLabel)) {
        $gameLabel = 'This server'
    }

    if (_TestProfileGame -Profile $Profile -KnownGame 'Valheim') {
        $snapshot.Note = 'Valheim player detection is not trusted yet. Idle shutdown stays conservative for this server.'
    } elseif ($gameLabel -eq 'This server') {
        $snapshot.Note = 'Trusted player detection is not available for this server yet. Idle shutdown stays conservative.'
    } else {
        $snapshot.Note = "$gameLabel player detection is not trusted yet. Idle shutdown stays conservative for this server."
    }


    return $snapshot
}

function _UpdatePlayerActivityState {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState) { return $null }
    Initialize-ServerManager -SharedState $SharedState

    $key = $Prefix.ToUpperInvariant()
    if (-not $SharedState.PlayerActivityState.ContainsKey($key)) {
        _ResetPlayerActivityTracking -Prefix $key -SharedState $SharedState
    }

    $state = $SharedState.PlayerActivityState[$key]
    if ($null -eq $state) {
        _ResetPlayerActivityTracking -Prefix $key -SharedState $SharedState
        $state = $SharedState.PlayerActivityState[$key]
    }

    try {
        if ($SharedState.RunningServers.ContainsKey($key) -and $SharedState.RunningServers[$key].StartTime) {
            $state.StartupAt = [datetime]$SharedState.RunningServers[$key].StartTime
        }
    } catch { }

    $snapshot = _GetPlayerObservationSnapshot -Prefix $key -Profile $Profile -SharedState $SharedState
    $state.DetectionSupported = [bool]$snapshot.Supported
    $state.DetectionAvailable = [bool]$snapshot.Available
    $state.DetectionSource = [string]$snapshot.Source
    $state.Note = [string]$snapshot.Note
    $state.ObservationKind=$snapshot.ObservationKind
    $state.ObservationAgeSeconds=$snapshot.AgeSeconds
    $state.TrustedZero=$snapshot.TrustedZero
    $state.EvidenceId=$snapshot.EvidenceId
    $state.EvidenceOwner=$snapshot.EvidenceOwner
    $state.EvidenceSource=$snapshot.Source
    $owner=$SharedState.PlayerObservationHealth[$key]
    if($owner.LastPositive -and (!$state.LastNonZeroAt -or $owner.LastPositive -gt $state.LastNonZeroAt)){
        if(!$state.FirstPlayerSeenAt){$state.FirstPlayerSeenAt=$owner.LastPositive}
        $state.LastNonZeroAt=$owner.LastPositive
        $state.LastBecameEmptyAt=$null
    }
    if ($snapshot.Available) {
        $now = Get-Date
        $currentCount = [Math]::Max(0, [int]$snapshot.Count)
        $previousCount = 0
        try { $previousCount = [int]$state.CurrentCount } catch { $previousCount = 0 }

        if ($currentCount -gt 0 -and $null -eq $state.FirstPlayerSeenAt) {
            $state.FirstPlayerSeenAt = $now
        }

        if ($currentCount -gt 0) {
            $state.LastNonZeroAt = $snapshot.ObservedAt
            $state.LastBecameEmptyAt = $null
        } elseif ($previousCount -gt 0) {
            $state.LastBecameEmptyAt = $now
        }

        $state.LastCount = $previousCount
        $state.CurrentCount = $currentCount
        $state.LastObservedAt = $snapshot.ObservedAt
    }

    return $state
}

function _TestCurrentPlayerEvidence {
    param([hashtable]$SharedState,[string]$Prefix,$Activity,[switch]$AllowOccupied)
    if(!$Activity.DetectionAvailable -or !$Activity.EvidenceId -or $Activity.LastObservedAt -isnot [datetime] -or
       ![object]::ReferenceEquals($SharedState.PlayerActivityState[$Prefix],$Activity)){return $false}
    $count=_PlayerCountValue $Activity.CurrentCount
    if($null -eq $count -or ($count -gt 0 -and !$AllowOccupied)){return $false}
    $owner=_PlayerEvidenceOwner $SharedState $Prefix
    $poll=$owner.Poll
    if(!$owner.Entry.Target -or !$owner.ProcessId -or !$owner.SessionTicks -or $owner.OwnerId -ne $Activity.EvidenceOwner -or
       $poll.Result -ne 'success' -or $poll.RequestId -ne $Activity.EvidenceId){return $false}
    $stamp=$Activity.LastObservedAt
    $age=((Get-Date)-$stamp).TotalSeconds
    if($age -lt 0 -or $stamp.ToUniversalTime().Ticks -lt $owner.SessionTicks){return $false}
    if($Activity.EvidenceSource -eq 'SatisfactoryApi'){
        return ($age -le 10 -and $poll.Source -eq 'SatisfactoryApi' -and ($count -gt 0 -or $Activity.TrustedZero))
    }
    $receipt=$owner.Receipt
    if(!$receipt -or $receipt.RequestId -ne $Activity.EvidenceId -or $receipt.Count -ne $count -or $receipt.At -ne $stamp -or
       $SharedState.LatestPlayerObservedAt[$Prefix] -ne $stamp -or $SharedState.LatestPlayerCounts[$Prefix] -ne $count -or
       ($count -eq 0 -and $SharedState.LatestPlayers[$Prefix].Count)){return $false}
    # A PZ request window permits only the worker's independent, native query.
    # Passive logs and prior successes do not confirm a current roster.
    switch($Activity.EvidenceSource){
        '7DaysToDieTelnet' {return ($age -le 25 -and $receipt.Source -eq 'telnet')}
        'MinecraftHeartbeat' {return ($age -le 120 -and $receipt.Source -eq 'rcon')}
        'PalworldRest' {return ($age -le 30 -and $receipt.Source -eq 'rest')}
        'ProjectZomboidLog' {return ($age -le 25 -and $receipt.Correlation -eq 'request_window')}
    }
    return $false
}

function _StartAutomaticPzRequest {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Idle','Scheduled')][string]$Source,[string]$Identity,[hashtable]$IdlePolicy)
    $idle = $Source -eq 'Idle'
    $attempts = if ($idle) { $SharedState.PzIdleAttempts } else { $SharedState.PzScheduledAttempts }
    $action = if ($idle) { 'Stop' } else { 'Restart' }

    # Reserve the retry window before Submit can yield to another monitor visit.
    [Threading.Monitor]::Enter($attempts.SyncRoot)
    try {
        $now = [datetime]::UtcNow
        $previous = $attempts[$Prefix]
        if ($previous -and (-not $idle -or $previous.Identity -eq $Identity)) {
            # Earlier scheduled entries were bare timestamps. Idle entries had only identity and time.
            $at = if ($previous.AtUtc) { [datetime]$previous.AtUtc } else { [datetime]$previous }
            if (($now - $at).TotalSeconds -lt 60) {
                if (-not $previous.Admission) {
                    $legacy = @{Source=$Source; AtUtc=$at; Admission='Unknown'; NoticePublication='Unknown'}
                    if ($idle) { $legacy.Identity=$Identity }
                    $attempts[$Prefix]=$legacy
                }
                return
            }
        }
        $attempt = @{Source=$Source; AtUtc=$now; Admission='Submitting'; NoticePublication='Pending'}
        if ($idle) { $attempt.Identity=$Identity }
        $attempts[$Prefix]=$attempt
    } finally { [Threading.Monitor]::Exit($attempts.SyncRoot) }

    $finished = $attempt.Clone()
    $finished.Admission='Unconfirmed'
    $finished.NoticePublication='Unknown'
    try {
        $request = Start-EccPzLifecycleRequest -SharedState $SharedState -Prefix $Prefix -Action $action -Source $Source -IdlePolicy $IdlePolicy
        if ($request.Accepted -isnot [bool]) { throw 'PZ request returned no admission decision.' }
        if ($request.Accepted) {
            $finished.Admission='Accepted'
            if ($request.NoticePublication -cin @('Queued','Unavailable','Unconfirmed','Failed')) {
                $finished.NoticePublication=$request.NoticePublication
            }
        } else {
            $finished.Admission='Refused'
            $finished.NoticePublication='NotAttempted'
        }
        return $request
    } finally {
        # A new idle deadline can replace this attempt while the manager is returning.
        [Threading.Monitor]::Enter($attempts.SyncRoot)
        try {
            if ([object]::ReferenceEquals($attempts[$Prefix],$attempt)) { $attempts[$Prefix]=$finished }
        } finally { [Threading.Monitor]::Exit($attempts.SyncRoot) }
    }
}

function _QueuePzIdleShutdown {
    param([string]$Prefix,[datetime]$DueAt,[hashtable]$SharedState,[hashtable]$IdlePolicy)
    if(Test-EccPzLifecyclePending $SharedState $Prefix){return $true}
    $activity=$IdlePolicy.Window.Activity
    if(!(_TestCurrentPlayerEvidence $SharedState $Prefix $activity)){return $false}
    $IdlePolicy.Window.EvidenceId=$activity.EvidenceId
    $IdlePolicy.Window.EvidenceOwner=$activity.EvidenceOwner
    $IdlePolicy.Window.ObservedAt=$activity.LastObservedAt
    $entry=$SharedState.RunningServers[$Prefix]
    $identity=([string]$entry.Pid)+'|'+([string]$entry.StartTime)+'|'+$DueAt.Ticks
    try {
        $request = _StartAutomaticPzRequest $SharedState $Prefix Idle $identity $IdlePolicy
    } catch {
        try { _Log "[$Prefix] Idle stop admission is unconfirmed. Check Operations before retrying." -Level WARN }
        catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        return $true
    }
    if ($request) {
        try {
            if ($request.Accepted) { _Log "[$Prefix] Idle timeout due; background player check queued. Stop requires a fresh confirmed-empty response." -Level INFO }
            else { _Log "[$Prefix] Idle stop not admitted: $($request.Reason)" -Level WARN }
        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    }
    # A handled idle visit skips other lifecycle work, including during the retry delay.
    return $true
}

function _CheckIdleShutdown {
    param(
        [string]$Prefix,
        [hashtable]$Profile,
        [hashtable]$SharedState
    )

    if (-not $Profile -or -not $SharedState -or -not $SharedState.RunningServers.ContainsKey($Prefix)) { return $false }

    $entry = $SharedState.RunningServers[$Prefix]
    if (-not $entry) { return $false }
    if ($entry.IdleShutdownAttempt.Active) { return $true }

    # Compute and submit against the same settings even if edited during observation.
    $settings = @{
        ShutdownIfNoPlayersAfterStartupMinutes = [string]$Profile.ShutdownIfNoPlayersAfterStartupMinutes
        ShutdownIfEmptyAfterLastPlayerLeavesMinutes = [string]$Profile.ShutdownIfEmptyAfterLastPlayerLeavesMinutes
    }
    $startupNoPlayersMinutes = _GetProfileIdleTimeoutMinutes -Profile $settings -Key 'ShutdownIfNoPlayersAfterStartupMinutes'
    $emptyAfterLeaveMinutes = _GetProfileIdleTimeoutMinutes -Profile $settings -Key 'ShutdownIfEmptyAfterLastPlayerLeavesMinutes'
    if ($startupNoPlayersMinutes -le 0 -and $emptyAfterLeaveMinutes -le 0) { return $false }
    $idlePid = [string]$entry.Pid
    $idleStart = $entry.StartTime

    $runtime = Get-ServerRuntimeState -Prefix $Prefix -SharedState $SharedState
    $runtimeCode = ''
    try { $runtimeCode = [string]$runtime.Code } catch { $runtimeCode = '' }
    $runtimeCode = $runtimeCode.ToLowerInvariant()
    if ($runtimeCode -notin @('online','joinable','waiting_first_player','idle_wait')) {
        return $false
    }

    $startupAt = Get-Date
    try {
        if ($entry.StartTime) {
            $startupAt = [datetime]$entry.StartTime
        }
    } catch { }

    $activity = _UpdatePlayerActivityState -Prefix $Prefix -Profile $Profile -SharedState $SharedState
    if ($null -eq $activity -or -not [object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$entry)) { return $false }
    if (-not $activity.DetectionSupported) { return $false }

    try {
        if (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') {
            _Trace7DaysToDieDebug -Prefix $Prefix -Message ("idle-check runtime={0} supported={1} available={2} currentCount={3} pendingRule={4} firstPlayerSeen={5} lastBecameEmpty={6} dueAt={7} note={8}" -f `
                $(if ($runtimeCode) { $runtimeCode } else { '<none>' }), $activity.DetectionSupported, $activity.DetectionAvailable, `
                $activity.CurrentCount, $(if ($activity.PendingRule) { $activity.PendingRule } else { '<none>' }), `
                $(if ($activity.FirstPlayerSeenAt) { ([datetime]$activity.FirstPlayerSeenAt).ToString('o') } else { '<none>' }), `
                $(if ($activity.LastBecameEmptyAt) { ([datetime]$activity.LastBecameEmptyAt).ToString('o') } else { '<none>' }), `
                $(if ($activity.ShutdownDueAt) { ([datetime]$activity.ShutdownDueAt).ToString('o') } else { '<none>' }), `
                $(if ($activity.Note) { $activity.Note } else { '<none>' }))
        }
    } catch { }

    $previousPendingRule = ''
    $previousShutdownDueAt = $null
    try { $previousPendingRule = [string]$activity.PendingRule } catch { $previousPendingRule = '' }
    try { $previousShutdownDueAt = $activity.ShutdownDueAt } catch { $previousShutdownDueAt = $null }

    if (-not $activity.DetectionAvailable -or !(_TestCurrentPlayerEvidence $SharedState $Prefix $activity -AllowOccupied)) {
        if ($activity.DetectionAvailable -and (_TestProfileGame $Profile ProjectZomboid)) {
            [void](_RequestProjectZomboidPlayersSnapshot -Prefix $Prefix -Profile $Profile -SharedState $SharedState)
        }
        $activity.PendingRule = 'signal_wait'
        $signalState = 'waiting_first_player'
        $signalDueAt = $null

        if (_TestProfileGame -Profile $Profile -KnownGame 'Satisfactory') {
            $activity.ShutdownDueAt = $null
            _TraceServerTimerDecision -Prefix $Prefix -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule 'signal_wait' -NewDueAt $null -Reason 'Satisfactory player count unavailable; idle shutdown paused' -SharedState $SharedState
            Set-ServerRuntimeState -Prefix $Prefix -State 'waiting_first_player' -Detail 'Player count unavailable. Idle shutdown paused until trusted data returns.' -SharedState $SharedState
            return $false
        }

        if ($startupNoPlayersMinutes -gt 0 -and $null -eq $activity.FirstPlayerSeenAt) {
            $signalState = 'waiting_first_player'
            $signalDueAt = $startupAt.AddMinutes($startupNoPlayersMinutes)
            if (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie') {
                $joinableAt = $null
                try { $joinableAt = $activity.JoinableAt } catch { $joinableAt = $null }
                if ($null -eq $joinableAt) {
                    $joinableAt = Get-Date
                    $activity.JoinableAt = $joinableAt
                }
                $signalDueAt = ([datetime]$joinableAt).AddMinutes($startupNoPlayersMinutes)
            }
        } elseif ($emptyAfterLeaveMinutes -gt 0 -and $null -ne $activity.FirstPlayerSeenAt -and $null -ne $activity.LastBecameEmptyAt) {
            $signalState = 'idle_wait'
            $signalDueAt = ([datetime]$activity.LastBecameEmptyAt).AddMinutes($emptyAfterLeaveMinutes)
        }

        $activity.ShutdownDueAt = $signalDueAt
        _TraceServerTimerDecision -Prefix $Prefix -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'waiting for trusted live player data before arming a concrete idle rule' -SharedState $SharedState

        if ($runtimeCode -in @('online','waiting_first_player','idle_wait')) {
            $detail = _FormatSignalWaitRuntimeDetail -StateCode $signalState -DueAt $signalDueAt
            Set-ServerRuntimeState -Prefix $Prefix -State $signalState -Detail $detail -SharedState $SharedState
        }
        return $false
    }

    $currentCount = 0
    try { $currentCount = [int]$activity.CurrentCount } catch { $currentCount = 0 }
    if ($currentCount -gt 0) {
        $activity.PendingRule = ''
        $activity.ShutdownDueAt = $null
        _TraceServerTimerDecision -Prefix $Prefix -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'players detected; idle shutdown timer cleared' -SharedState $SharedState
        Set-ServerRuntimeState -Prefix $Prefix -State 'online' -Detail ("{0} player(s) online." -f $currentCount) -SharedState $SharedState
        return $false
    }

    $key = $Prefix.ToUpperInvariant()
    try {
        if ($activity.StartupAt) {
            $startupAt = [datetime]$activity.StartupAt
        }
    } catch { }

    if ($startupNoPlayersMinutes -gt 0 -and $null -eq $activity.FirstPlayerSeenAt) {
        $dueAt = $startupAt.AddMinutes($startupNoPlayersMinutes)
        if($activity.JoinableAt -and (_TestProfileGame $Profile 7DaysToDie)){$dueAt=([datetime]$activity.JoinableAt).AddMinutes($startupNoPlayersMinutes)}
        $activity.PendingRule = 'first_player'
        $activity.ShutdownDueAt = $dueAt

        if ((Get-Date) -ge $dueAt) {
            if($activity.LastObservedAt -lt $dueAt -or !(_TestCurrentPlayerEvidence $SharedState $Prefix $activity)){return $false}
            try { _TraceServerTimerDecision -Prefix $key -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'first-player idle timeout reached' -SharedState $SharedState -Action 'expire' } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
            $reason = "No players joined within ${startupNoPlayersMinutes} minute(s) after startup."
            if (_TestProfileGame -Profile $Profile -KnownGame ProjectZomboid) {
                if (-not [object]::ReferenceEquals($SharedState.RunningServers[$key],$entry)) { return $false }
                return (_QueuePzIdleShutdown -Prefix $key -DueAt $dueAt -SharedState $SharedState -IdlePolicy @{
                    Profile=$Profile; StartupMinutes=$settings.ShutdownIfNoPlayersAfterStartupMinutes; EmptyMinutes=$settings.ShutdownIfEmptyAfterLastPlayerLeavesMinutes
                    Window=@{Entry=$entry; Pid=$idlePid; StartTime=$idleStart; Activity=$activity; Rule='first_player'; DueAt=$dueAt}
                })
            }
            return (_CompleteIdleLifecycleStop $key $Profile $SharedState $activity $reason idle_first_player $entry $settings)
        }

        _TraceServerTimerDecision -Prefix $key -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'arming first-player idle window after startup' -SharedState $SharedState
        Set-ServerRuntimeState -Prefix $key -State 'waiting_first_player' -Detail ("Waiting for first player. Idle shutdown in {0}." -f (_FormatCountdownShort -DueAt $dueAt)) -SharedState $SharedState
        return $false
    }

    if ($emptyAfterLeaveMinutes -gt 0 -and $null -ne $activity.FirstPlayerSeenAt) {
        if ($null -eq $activity.LastBecameEmptyAt) {
            $activity.LastBecameEmptyAt = Get-Date
        }

        $dueAt = ([datetime]$activity.LastBecameEmptyAt).AddMinutes($emptyAfterLeaveMinutes)
        $activity.PendingRule = 'empty_after_leave'
        $activity.ShutdownDueAt = $dueAt

        if ((Get-Date) -ge $dueAt) {
            if($activity.LastObservedAt -lt $dueAt -or !(_TestCurrentPlayerEvidence $SharedState $Prefix $activity)){return $false}
            try { _TraceServerTimerDecision -Prefix $key -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'empty-server idle timeout reached' -SharedState $SharedState -Action 'expire' } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
            $reason = "Server stayed empty for ${emptyAfterLeaveMinutes} minute(s) after the last player left."
            if (_TestProfileGame -Profile $Profile -KnownGame ProjectZomboid) {
                if (-not [object]::ReferenceEquals($SharedState.RunningServers[$key],$entry)) { return $false }
                return (_QueuePzIdleShutdown -Prefix $key -DueAt $dueAt -SharedState $SharedState -IdlePolicy @{
                    Profile=$Profile; StartupMinutes=$settings.ShutdownIfNoPlayersAfterStartupMinutes; EmptyMinutes=$settings.ShutdownIfEmptyAfterLastPlayerLeavesMinutes
                    Window=@{Entry=$entry; Pid=$idlePid; StartTime=$idleStart; Activity=$activity; Rule='empty_after_leave'; DueAt=$dueAt}
                })
            }
            return (_CompleteIdleLifecycleStop $key $Profile $SharedState $activity $reason idle_after_leave $entry $settings)
        }

        _TraceServerTimerDecision -Prefix $key -Timer 'idle_shutdown' -OldRule $previousPendingRule -OldDueAt $previousShutdownDueAt -NewRule $activity.PendingRule -NewDueAt $activity.ShutdownDueAt -Reason 'arming empty-server idle window after the last player left' -SharedState $SharedState
        Set-ServerRuntimeState -Prefix $key -State 'idle_wait' -Detail ("Server empty. Idle shutdown in {0}." -f (_FormatCountdownShort -DueAt $dueAt)) -SharedState $SharedState
        return $false
    }

    return $false
}

function _GetMonitorSlowProfileThresholdMs {
    param(
        [object]$Profile = $null
    )

    $defaultMs = 1500
    $default7DaysMs = 6000
    try {
        if ($script:State -and $script:State.Settings -and $script:State.Settings.ContainsKey('MonitorSlowProfileThresholdMs')) {
            $value = [int]$script:State.Settings.MonitorSlowProfileThresholdMs
            if ($value -gt 0) { return $value }
        }
    } catch { }

    try {
        if ($script:State -and $script:State.Settings -and $script:State.Settings.ContainsKey('MonitorSlowProfileThresholdMs7DaysToDie')) {
            $value = [int]$script:State.Settings.MonitorSlowProfileThresholdMs7DaysToDie
            if ($value -gt 0) { return $value }
        }
    } catch { }

    try {
        if ($Profile -and (_TestProfileGame -Profile $Profile -KnownGame '7DaysToDie')) {
            return $default7DaysMs
        }
    } catch { }

    return $defaultMs
}

function _LogMonitorProfileDuration {
    param(
        [string]$Prefix,
        [object]$Profile,
        [int]$ElapsedMs
    )

    $slowKey="MonitorSlowProfile::${Prefix}"
    if (-not (Test-EccHumanDebugEnabled $script:State.Settings)) {
        # Retire only this timing window. Operational error throttles survive.
        if ($script:ErrorThrottle -and $script:ErrorThrottle.ContainsKey($slowKey)) {
            $script:ErrorThrottle.Remove($slowKey)
        }
        return
    }

    $gameName = ''
    try { $gameName = _CoalesceStr $Profile.GameName $Prefix } catch { $gameName = $Prefix }

    _Log "Monitor profile [$Prefix][$gameName] ${ElapsedMs}ms" -Level DEBUG

    $slowThresholdMs = _GetMonitorSlowProfileThresholdMs -Profile $Profile
    if ($ElapsedMs -ge $slowThresholdMs -and (Test-EccHumanDebugEnabled $script:State.Settings)) {
        _LogThrottled -Key $slowKey -Msg "Monitor profile [$Prefix][$gameName] was slow: ${ElapsedMs}ms (threshold ${slowThresholdMs}ms)." -Level WARN -WindowSeconds 30 -DebugOnly
    }
}

function _GetNotificationGameName {
    param(
        [object]$Profile,
        [string]$Prefix = ''
    )

    try {
        if ($Profile -and $Profile.GameName -and "$($Profile.GameName)".Trim() -ne '') {
            return "$($Profile.GameName)".Trim()
        }
    } catch { }

    if (-not [string]::IsNullOrWhiteSpace($Prefix)) {
        return $Prefix.ToUpperInvariant()
    }

    return 'Server'
}

function _JoinNotificationParts {
    param([object[]]$Parts)

    $items = New-Object 'System.Collections.Generic.List[string]'
    foreach ($part in @($Parts)) {
        if ($null -eq $part) { continue }
        $text = "$part".Trim()
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $items.Add($text) | Out-Null
        }
    }

    return ($items -join ' | ')
}

function _GetDiscordCommandContextEntry {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState -or -not $SharedState.ContainsKey('DiscordCommandContext')) {
        return $null
    }

    $key = $Prefix.ToUpperInvariant()
    if (-not $SharedState.DiscordCommandContext.ContainsKey($key)) {
        return $null
    }

    $entry = $SharedState.DiscordCommandContext[$key]
    if ($null -eq $entry) {
        $SharedState.DiscordCommandContext.Remove($key)
        return $null
    }

    try {
        if ($entry.ExpiresAt -and ((Get-Date) -ge [datetime]$entry.ExpiresAt)) {
            $SharedState.DiscordCommandContext.Remove($key)
            return $null
        }
    } catch {
        $SharedState.DiscordCommandContext.Remove($key)
        return $null
    }

    return $entry
}

function _ClearDiscordCommandContext {
    param(
        [string]$Prefix,
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Prefix) -or -not $SharedState -or -not $SharedState.ContainsKey('DiscordCommandContext')) {
        return
    }

    $key = $Prefix.ToUpperInvariant()
    if ($SharedState.DiscordCommandContext.ContainsKey($key)) {
        $SharedState.DiscordCommandContext.Remove($key)
    }
}

function _ShouldSuppressDiscordLifecycleWebhook {
    param(
        [string]$Prefix,
        [string]$Tag,
        [hashtable]$SharedState = $script:State
    )

    $normalizedTag = if ([string]::IsNullOrWhiteSpace($Tag)) { '' } else { $Tag.Trim().ToUpperInvariant() }
    $prefixKey = if ([string]::IsNullOrWhiteSpace($Prefix)) { '' } else { $Prefix.Trim().ToUpperInvariant() }

    if ([string]::IsNullOrWhiteSpace($normalizedTag) -or [string]::IsNullOrWhiteSpace($prefixKey) -or -not $SharedState) {
        return $false
    }

    if ($normalizedTag -in @('ONLINE','JOINABLE')) {
        $runtimeCode = ''
        $shutdownNow = $false
        $isRunningNow = $false

        try {
            $runtime = Get-ServerRuntimeState -Prefix $prefixKey -SharedState $SharedState
            if ($runtime) { $runtimeCode = [string]$runtime.Code }
        } catch { $runtimeCode = '' }

        try {
            if ($SharedState.ShutdownFlags -and $SharedState.ShutdownFlags.ContainsKey($prefixKey)) {
                $shutdownNow = [bool]$SharedState.ShutdownFlags[$prefixKey]
            }
        } catch { $shutdownNow = $false }

        try {
            if ($SharedState.RunningServers -and $SharedState.RunningServers.ContainsKey($prefixKey)) {
                $srvEntry = $SharedState.RunningServers[$prefixKey]
                $srvPid = $null
                try { $srvPid = $srvEntry.Pid } catch { $srvPid = $null }
                if ($srvPid) {
                    $liveProcess = $null
                    try { $liveProcess = Get-Process -Id $srvPid -ErrorAction Stop } catch { $liveProcess = $null }
                    $isRunningNow = ($liveProcess -and -not $liveProcess.HasExited)
                }
            }
        } catch { $isRunningNow = $false }

        $runtimeCode = $runtimeCode.ToLowerInvariant()
        if ($shutdownNow) { return $true }
        if ($runtimeCode -in @('stopping','stopped','idle_shutdown','failed','blocked','startup_failed')) { return $true }
        if (-not $isRunningNow) { return $true }
    }

    $entry = _GetDiscordCommandContextEntry -Prefix $prefixKey -SharedState $SharedState
    if ($null -eq $entry) { return $false }

    $command = ''
    try { $command = "$($entry.Command)".Trim().ToLowerInvariant() } catch { $command = '' }

    switch ($command) {
        'start' {
            return ($normalizedTag -in @('STARTING'))
        }
        'stop' {
            return ($normalizedTag -in @('SAVING', 'WAITING'))
        }
        'restart' {
            return ($normalizedTag -in @('RESTARTING', 'STARTING', 'ONLINE'))
        }
    }

    return $false
}

function Send-DiscordGameEvent {
    param(
        [hashtable]$Profile,
        [string]$Prefix,
        [string]$Event,
        [hashtable]$Values = $null,
        [string]$Tag = '',
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Event)) { return $false }

    $normalizedEvent = $Event.Trim().ToLowerInvariant()
    $resolvedTag = if ([string]::IsNullOrWhiteSpace($Tag)) { '' } else { $Tag.Trim().ToUpperInvariant() }

    if ([string]::IsNullOrWhiteSpace($resolvedTag)) {
        switch ($normalizedEvent) {
            'starting' { $resolvedTag = 'STARTING' }
            'online' { $resolvedTag = 'ONLINE' }
            'joinable' { $resolvedTag = 'JOINABLE' }
            'restarting' { $resolvedTag = 'RESTARTING' }
            'restarted_auto' { $resolvedTag = 'ONLINE' }
            'restarted' { $resolvedTag = 'ONLINE' }
            'scheduled_restart_done' { $resolvedTag = 'ONLINE' }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($resolvedTag) -and (_ShouldSuppressDiscordLifecycleWebhook -Prefix $Prefix -Tag $resolvedTag -SharedState $SharedState)) {
        _TraceDiscordSendDecision -Prefix $Prefix -Profile $Profile -Event $Event -Tag $resolvedTag -Action 'suppress' -Reason 'game event was suppressed by the shared lifecycle guard' -SharedState $SharedState
        return $false
    }

    if ($normalizedEvent -in @('players_none','players_list')) {
        $runtimeCode = ''
        $isRunningNow = $false
        try {
            $runtime = Get-ServerRuntimeState -Prefix $Prefix -SharedState $SharedState
            if ($runtime) { $runtimeCode = [string]$runtime.Code }
        } catch { $runtimeCode = '' }

        try {
            if ($SharedState -and $SharedState.RunningServers -and $SharedState.RunningServers.ContainsKey($Prefix.ToUpperInvariant())) {
                $srvEntry = $SharedState.RunningServers[$Prefix.ToUpperInvariant()]
                $srvPid = $null
                try { $srvPid = $srvEntry.Pid } catch { $srvPid = $null }
                if ($srvPid) {
                    $liveProcess = $null
                    try { $liveProcess = Get-Process -Id $srvPid -ErrorAction Stop } catch { $liveProcess = $null }
                    $isRunningNow = ($liveProcess -and -not $liveProcess.HasExited)
                }
            }
        } catch { $isRunningNow = $false }

        $runtimeCode = $runtimeCode.ToLowerInvariant()
        if ((-not $isRunningNow) -or $runtimeCode -in @('stopping','stopped','idle_shutdown','failed','blocked','startup_failed')) {
            _TraceDiscordSendDecision -Prefix $Prefix -Profile $Profile -Event $Event -Action 'suppress' -Reason 'player roster event was skipped because the server was not in a live running state' -SharedState $SharedState
            return $false
        }
    }

    $message = if ($null -ne $Values) {
        New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event $Event -Values $Values
    } else {
        New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event $Event
    }

    if ($normalizedEvent -in 'online','restarted_auto','idle_shutdown') {
        # These events report admission at the queue. A later trace failure
        # cannot withdraw an admitted notice or authorize a second attempt.
        $queued=_Webhook -Message $message -SkipDebugTrace -PassThru
        try {
            if ($queued) {
                _TraceDiscordSendDecision -Prefix $Prefix -Profile $Profile -Event $Event -Tag $resolvedTag -Action 'queue' -Reason 'game notice queued for Discord delivery' -Message $message -SharedState $SharedState
            } else {
                _TraceDiscordSendDecision -Prefix $Prefix -Profile $Profile -Event $Event -Tag $resolvedTag -Action 'drop' -Reason 'game notice was not queued' -SharedState $SharedState
            }
        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        return $queued
    }
    _TraceDiscordSendDecision -Prefix $Prefix -Profile $Profile -Event $Event -Tag $resolvedTag -Action 'queue' -Reason 'game event queued for Discord delivery' -Message $message -SharedState $SharedState
    _Webhook -Message $message -SkipDebugTrace
    return $true
}

function _SendDiscordLifecycleWebhook {
    param(
        [hashtable]$Profile,
        [string]$Prefix,
        [string]$Event,
        [hashtable]$Values = $null,
        [string]$Tag = '',
        [hashtable]$SharedState = $script:State
    )

    if ([string]::IsNullOrWhiteSpace($Event)) { return $false }

    $resolvedTag = if ([string]::IsNullOrWhiteSpace($Tag)) { '' } else { $Tag.Trim().ToUpperInvariant() }
    if ([string]::IsNullOrWhiteSpace($resolvedTag)) {
        switch ($Event.ToLowerInvariant()) {
            'online' { $resolvedTag = 'ONLINE' }
            'joinable' { $resolvedTag = 'JOINABLE' }
            'restarted_auto' { $resolvedTag = 'ONLINE' }
            'restarted' { $resolvedTag = 'ONLINE' }
            'scheduled_restart_done' { $resolvedTag = 'ONLINE' }
        }
    }

    return (Send-DiscordGameEvent -Profile $Profile -Prefix $Prefix -Event $Event -Values $Values -Tag $resolvedTag -SharedState $SharedState)
}

function _GetDiscordFlavorData {
    param(
        [object]$Profile,
        [string]$Prefix = ''
    )

    # Discord's speaker is one human employee inside the Etherium Command Center
    # bunker. His boss is a demon overlord. ECC is the workplace, never a second
    # speaker. Keep his careless desk habits separate from actual server facts.
    # Existing flavor stays available; shorter additions broaden each pool.
    $gameKey = _NormalizeGameIdentity (_GetProfileKnownGame -Profile $Profile)
    $theme = switch ($gameKey) {
        '7daystodie'    { @('wasteland', 'bedroll', 'the blood moon', 'survivors', 'Navezgane') }
        'hytale'        { @('realm', 'portal', 'portal trouble', 'adventurers', 'the wilds') }
        'palworld'      { @('island operation', 'Palbox', 'the tower syndicate', 'Pal tamers', 'the islands') }
        'projectzomboid'{ @('safehouse', 'radio', 'the Knox County horde', 'survivors', 'Knox County') }
        'satisfactory' { @('factory floor', 'conveyor', 'a blown power grid', 'pioneers', 'the frontier') }
        'valheim'      { @('longhouse', 'longship', 'trolls', 'vikings', 'the realms') }
        'spt'          { @('exclusion zone', 'stash', 'Scavs near extraction', 'PMCs', 'Tarkov') }
        'minecraft'    { @('overworld', 'redstone', 'creepers', 'builders', 'the overworld') }
        default        { @('server', 'operations', 'trouble in the field', 'crew', 'the field') }
    }
    $data = [ordered]@{
        StartLead = @(
            'I am at the [world] controls. My boss is watching, so I have stopped spinning in my chair.',
            'I found the [tool] checklist under my lunch. Very professional operation down here.',
            'I am watching the startup lights and trying to remember which ones cost me my job.',
            'I put my feet down when the bunker camera moved. Timing is most of my skill set.',
            'I have the [place] desk covered. The coffee stain covers the rest.',
            'I am supervising this from Etherium Command Center, where the supervisor has horns and I have rent.',
            'I have straightened my badge for the camera. The rest of me remains a staffing mistake.',
            'I am hovering over the controls with the confidence of someone who misplaced the manual.',
            'I was having a lovely time doing nothing. My demon overlord boss has opinions about that.',
            'I am keeping the [world] checklist in view. I drew a little skull on the difficult bit.',
            'I knocked my pen into the vent again. I am calling that a separate department.',
            'I am at the console, pretending the ominous breathing behind me is ventilation.',
            'I have one eye on the [tool] panel and one on my boss. Neither is reassuring.',
            'I am doing the [world] shift from a chair held together by optimism and a stolen bolt.',
            'I am acting casual. My boss can smell fear, and apparently overtime too.'
        )
        ReadyLead = @(
            'I am taking this as a brief opportunity to look employable.',
            'I would celebrate, but my demon boss records enthusiasm as spare capacity.',
            'I have practiced my confident nod. It looks like a minor neck injury.',
            'I am smiling at the bunker camera. Please let that count as a performance review.',
            'I am keeping my coffee away from the [tool] panel for at least another minute.',
            'I have my [world] report ready. The margins are mostly lunch.',
            'I am choosing to enjoy this before my boss discovers another responsibility.',
            'I would put my feet up, but I can hear hooves in the corridor.',
            'I am pretending the [place] desk always looks this organized from a distance.',
            'I have not been summoned to the boss yet. That is my preferred bonus scheme.',
            'I am filing this under reasons to keep paying me.',
            'I almost saluted the camera with a sandwich. Caught myself halfway.',
            'I am wearing my responsible face. It is making my jaw ache.',
            'I have put the [world] clipboard somewhere sensible. I will remember where eventually.',
            'I am enjoying a moment of peace in Etherium Command Center. Quietly. He hears things.'
        )
        JoinableTip = @(
            'I would pack for [threat]. My own emergency kit is a biscuit and a resignation letter.',
            'I will be at the [world] desk if you need me. Please do not tell my boss about the nap pillow.',
            'I have the [role] clipboard upside down again. You carry on; I will look busy.',
            'I recommend watching for [threat]. My boss makes that look like a team-building exercise.',
            'I am waving you in from the bunker. The trembling is just my customer-service technique.',
            'I would come along to [place], but my demon boss considers escape a leave request.',
            'I have left you the adventures and kept myself the paperwork. Terrible career choice.',
            'I will mind the [tool] desk. Someone has to keep this chair warm under supervision.',
            'I packed a motivational speech for the [role], then used it as a coaster.',
            'I would wish you luck, but I need most of mine for the next staff meeting.',
            'I am at Etherium Command Center, trying to look less replaceable than the coffee machine.',
            'I advise caution around [threat]. I advise considerably more around my boss.',
            'I will be here sorting forms by how frightening they look.',
            'I am giving you my best professional wave. Ignore the pen stuck to my sleeve.',
            'I hope your trip to [place] goes better than my attempt to ask for a raise.'
        )
        SaveLead = @(
            'I take the [world] records seriously. My own timesheet is where I exercise creativity.',
            'I have moved my drink away from the paperwork. My boss calls that professional development.',
            'I am watching the save desk instead of guessing. I would like to remain on payroll.',
            'I found the archive checklist in my snack drawer. An excellent filing system until inspected.',
            'I am keeping my elbows off the [tool] controls. Personal growth, apparently.',
            'I have the [role] records on my checklist. My coffee order is on there twice.',
            'I am trying to look meticulous while my demon boss stares through the office glass.',
            'I treat the [world] archive with the respect normally reserved for my boss opening the door.',
            'I have uncapped my official pen. The ink went on my thumb, so the paperwork knows I care.',
            'I am watching the records desk. Losing my lunch was embarrassing enough for one shift.',
            'I have a folder for this and a much larger folder for excuses.',
            'I am concentrating. The overlord calls missing records a personnel opportunity.',
            'I put the [place] paperwork above the crumbs. That is the clean shelf.',
            'I am keeping this part of the job off my improvisation list.',
            'I am standing by the archive panel with both hands visibly away from my coffee.'
        )
        WaitLead = @(
            'I am using the pause to find the pen I am apparently already holding.',
            'I can wait. My demon boss calls it loitering when I look comfortable.',
            'I am watching the [world] clock and pretending patience was my idea.',
            'I have stopped tapping the [tool] panel. The camera turned toward me.',
            'I am holding here, very professionally eating the last biscuit.',
            'I am keeping my hands visible. The overlord gets suspicious when I look helpful.',
            'I was going to tidy the desk during this pause. Then I remembered my commitment to sitting.',
            'I am counting along quietly. My boss dislikes both delays and my counting voice.',
            'I have time to straighten the [role] clipboard. It immediately fell over again.',
            'I am letting the timer do its job while I negotiate with my chair.',
            'I am at the [place] desk, waiting with what I hope looks like purpose.',
            'I would hum, but the last time I did that my boss answered through the wall.',
            'I am supervising the pause. Finally, a task aligned with my natural talents.',
            'I have my hand near the checklist and nowhere near a career-ending shortcut.',
            'I am waiting here in Etherium Command Center. Even the clock sounds disappointed in me.'
        )
        StopLead = @(
            'I am putting the [world] clipboard down before someone adds another task to it.',
            'I would call this a break, but my demon boss can hear forbidden words.',
            'I am easing away from the [tool] desk with the dignity of a man tangled in his headset.',
            'I have reached the part of the shift where I pretend to organize pencils.',
            'I am keeping my chair warm in case the overlord mistakes silence for unemployment.',
            'I have closed the [place] paperwork. On my tie, as it turns out.',
            'I am trying to look available without attracting actual work.',
            'I would celebrate the quiet if I trusted anything quiet in this bunker.',
            'I am filing the [role] clipboard under tomorrow-me can reach that.',
            'I have my hand off the controls and my eye on the boss door.',
            'I am enjoying the lack of buttons to press for as long as management allows.',
            'I would leave the desk, but the camera follows my badge more enthusiastically than I do.',
            'I am keeping my report short. Long reports give my boss more places to find me in them.',
            'I have straightened one pile of papers. The other pile has become a floor problem.',
            'I am still here in Etherium Command Center. The machinery gets breaks; I get a chair.'
        )
        RestartLead = @(
            'I have the [world] restart checklist. The back is my unfinished doodle of a better job.',
            'I am following the sequence while my demon boss follows every movement of my hands.',
            'I have moved the mug off the [tool] panel. Yes, that is where I had put it.',
            'I am doing the responsible part now so I can return to looking casually terrified.',
            'I am keeping the [place] procedure in view. Improvisation gets its own disciplinary form.',
            'I am holding the clipboard like I understand my own handwriting.',
            'I would say I have this under control, but my boss treats that as a binding contract.',
            'I am at the [world] controls, wearing a confidence I definitely did not earn.',
            'I have set aside my snack for this. Please record the sacrifice, quietly.',
            'I am checking the steps twice because I spent the first pass worrying about payroll.',
            'I have my finger on the checklist. My sleeve is in the mustard.',
            'I am giving the [role] desk my full attention, minus the part listening for hooves.',
            'I am trying to make this look routine before my boss asks why I am sweating.',
            'I have found the procedure folder. It was propping up the short leg of my desk.',
            'I am concentrating on the controls. The overlord has a very permanent idea of probation.'
        )
        CrashLead = @(
            'I nearly dropped the [world] clipboard. Then I committed to dropping it.',
            'I am reading the failure report with the calm expression I keep for cameras.',
            'I heard the alert and briefly considered changing departments through an air vent.',
            'I have put my snack down. That is how you can tell I am professionally alarmed.',
            'I am checking the [tool] readout, not looking forward to the boss reading my name.',
            'I am trying to breathe quietly. My demon boss calls audible panic a distraction.',
            'I have found the incident form. It already has a box for my employee number.',
            'I would blame [threat], but I need actual evidence before I fill in that part.',
            'I am staring at the [place] desk and mentally pricing a less haunted career.',
            'I knocked my chair over standing up. That is the only cause I can personally confirm.',
            'I am writing down what I know before fear starts contributing its own details.',
            'I have my [role] notes ready and absolutely no desire for an executive visit.',
            'I am keeping the error report straight. My badge is the thing currently upside down.',
            'I was having an excellent unproductive minute before this.',
            'I am at Etherium Command Center, where the alarms are loud and my boss is listening.'
        )
        Caution = @(
            'I would keep the logs handy. My demon boss considers vague explanations a hobby to punish.',
            'I am watching the [world] readout; please keep an eye on your end too.',
            'I recommend checking the details before celebrating. My premature victory dance is on CCTV.',
            'I would keep the [tool] panel in view. I have already misplaced enough things today.',
            'I am leaving the cheerful promises to employees with better severance terms.',
            'I suggest keeping the report nearby. My boss enjoys asking for it while I am chewing.',
            'I am checking the numbers before I put my name beside them. Rare wisdom from this desk.',
            'I would watch for [threat], and I would read the actual errors before blaming it.',
            'I am treating this as a reason to sit upright for a bit.',
            'I would rather check twice than attend another meeting in the room with the scorch marks.',
            'I am keeping the [place] report open. It hides my doodles from the camera.',
            'I recommend keeping one eye on the console. Mine keeps wandering toward the exit.',
            'I am taking the warning seriously, despite what my chair posture suggests.',
            'I have no comforting guesses to offer. My last guess got its own review meeting.',
            'I am watching from the bunker. Please bring facts if you come down here; the boss eats excuses.'
        )
        StatusLead = @(
            'I have the [world] readout here, right beside the sandwich I was pretending not to eat.',
            'I am reading the [tool] panel aloud. My boss calls this the minimum expected effort.',
            'I have the numbers in front of me and the demon overlord uncomfortably behind me.',
            'I am passing along the [place] desk report before my coffee reaches it.',
            'I checked the board. I even put my feet down for it.',
            'I have the [role] report in hand. The clipboard bruise is my own contribution.',
            'I am reporting from Etherium Command Center, beneath a camera that never takes lunch.',
            'I have stopped doodling long enough to read this properly.',
            'I am using the actual readout. Optimism does not survive my boss checking the figures.',
            'I found the [world] report under a memo about desk cleanliness. Awkward.',
            'I am reading this with my serious face. Please do not make me hold it too long.',
            'I have the figures ready, which briefly makes me look like a sensible hiring decision.',
            'I am keeping this report factual. The excuses are in a different drawer.',
            'I have checked the desk display while pretending the boss shadow is normal lighting.',
            'I am passing you the readout before management turns it into a meeting.'
        )
        OperatorCrashLead = @(
            'I am watching the recovery plan and hoping my boss watches something else.',
            'I have my recovery checklist out. It was underneath the biscuit tin.',
            'I am staying at the desk; hiding in the supply cupboard did not help my last review.',
            'I am keeping track of the retry count and my rapidly shrinking confidence.',
            'I have the recovery notes open. I am trying to stop nodding at them like they are my boss.',
            'I am making room for the incident report by sweeping my crumbs into my own lap.',
            'I would pace, but the headset cable has already defeated that strategy.',
            'I am pretending this is ordinary desk work. My demon boss has an excellent view of the act.',
            'I have my hand on the checklist so it cannot fall off the desk again.',
            'I am following the recovery steps with the enthusiasm of someone who needs this paycheck.',
            'I am keeping the report visible and the job listings face down.',
            'I have abandoned my break on the technicality that nobody approved it.',
            'I am watching the next attempt. My boss is watching my pulse, probably.',
            'I am sitting upright until this stops looking like a personnel matter.',
            'I have a plan on the board and a very unconvincing smile for the camera.'
        )
        OperatorStandDownLead = @(
            'I am keeping my hands off another retry. My boss already has enough material.',
            'I am leaving the restart lever alone and quietly updating my excuses folder.',
            'I have stopped reaching for the button. Even I can learn under sufficient demonic supervision.',
            'I am staying clear of another attempt until the problem gets attention.',
            'I would love a heroic comeback, but I would also love continued employment.',
            'I am keeping the incident notes ready and my elbows away from the controls.',
            'I have reached the point where looking busy means reading the logs.',
            'I am standing down with what I hope resembles professional judgment.',
            'I am leaving this on the board. Hiding it behind my lunch would fool nobody.',
            'I have put the checklist flat so my shaking hands are less obvious.',
            'I am resisting the very stupid idea of pressing harder.',
            'I am keeping this visible for whoever can fix it, preferably before the boss arrives.',
            'I have run out of casual expressions. This is my formal worried one.',
            'I am holding here, because the overlord notices repeated explosions in the same budget line.',
            'I am still at my desk. I would appreciate that detail surviving the report.'
        )
        OperatorBlockedLead = @(
            'I am leaving that control alone. My boss already doubts my survival instincts.',
            'I have read the warning instead of leaning on the button. A strong day for me.',
            'I am not volunteering my job for this particular shortcut.',
            'I have enough trouble explaining the coffee stain on my access badge.',
            'I am keeping my hands on the desk where the bunker camera can appreciate my restraint.',
            'I would rather disappoint you briefly than meet my demon boss in person.',
            'I am taking the red light seriously, even from this extremely casual chair position.',
            'I have parked my enthusiasm next to the unsigned liability form.',
            'I am leaving this for a proper fix. My improvisation privileges are emotionally suspended.',
            'I have enough paperwork without adding a page titled why I ignored the warning.',
            'I am keeping the warning visible. It gives my terrified expression useful context.',
            'I am declining the opportunity to become a cautionary training slide.',
            'I would shrug more casually if the overlord camera were facing away.',
            'I am keeping the button unpressed and my employee number out of the headline.',
            'I have chosen caution. Please remember this during the next accusation of carelessness.'
        )
        OperatorStartupFailLead = @(
            'I am reading the startup report before my demon boss reads my employment contract.',
            'I have the failure notes here. The trembling is mine, not additional telemetry.',
            'I was about to look pleased with myself. Saved me an embarrassing expression.',
            'I am trying to look useful while I review the boot details.',
            'I have put the startup paperwork on top of my lunch. Priorities under duress.',
            'I am looking at the actual error instead of guessing which demon did it.',
            'I have my incident pen ready. Unfortunately it is the one shaped like a duck.',
            'I am keeping this on the board even though my career would prefer a nice landscape.',
            'I would sigh, but the boss microphone makes that sound like insubordination.',
            'I am reviewing the startup notes from a suddenly much less comfortable chair.',
            'I have stopped rehearsing my success report. Very efficient of the universe.',
            'I am reading every line now, including the bits I hoped were somebody else''s job.',
            'I have put my feet on the floor for the incident. Both of them, even.',
            'I am trying to keep my badge out of the error report photograph.',
            'I am still at Etherium Command Center, where failed starts become very personal meetings.'
        )
        OperatorRestartFailLead = @(
            'I am reviewing the restart report before the overlord reviews my usefulness.',
            'I have misplaced my confident attitude. The error details are still right here.',
            'I am reading the reboot notes with the expression my boss calls barely acceptable.',
            'I have set my lunch aside for another unscheduled helping of job anxiety.',
            'I am keeping the failure visible. My desk mess is doing its best to disagree.',
            'I was going to take credit for this. I have wisely delayed that announcement.',
            'I am looking at the restart details and listening for the boss door.',
            'I have my report ready, minus the coffee-ring signature.',
            'I am holding the clipboard against my chest like it offers contractual protection.',
            'I would make a joke, but my demon boss counts those as evidence of spare time.',
            'I am giving the reboot notes my attention before they become my exit interview.',
            'I have straightened my tie. It has not improved the situation, but the camera noticed.',
            'I am trying to separate useful facts from the screaming inside my head.',
            'I have abandoned the casual lean. My chair nearly made the decision for me.',
            'I am keeping the restart report handy and my explanation mercifully honest.'
        )
        OperatorOrderLead = @(
            'I heard you over the ventilation. I was definitely not asleep under the headset.',
            'I have your request on the desk. My boss likes seeing me do things to justify wages.',
            'I am putting my snack down and my employee face on.',
            'I caught that. The clipboard I knocked over is unrelated to your request.',
            'I am paying attention now. Please let that be the version my boss hears.',
            'I have stopped swiveling long enough to look like the assigned operator.',
            'I am on shift in Etherium Command Center, as the camera keeps reminding me.',
            'I have your note in front of me and the demon overlord somewhere behind the glass.',
            'I am taking this seriously from a deeply unserious sitting position.',
            'I have uncrossed my feet. Management considers that a promising start.',
            'I heard the request. My pen rolled away in protest, but I am still here.',
            'I am wearing my helpful expression. It looks a lot like fear at this desk.',
            'I have put this above doodling in my immediate priorities.',
            'I am at the controls. The boss can keep the horns; I just need the paycheck.',
            'I have made room on the desk by moving everything onto another problem.'
        )
        OperatorStatusLead = @(
            'I am checking the board before my demon boss asks why you had to ask twice.',
            'I have my reading glasses on. They were on my head during the entire search.',
            'I am pulling up the figures with what I hope looks like practiced efficiency.',
            'I have stopped using the report as a coaster. Give me a professional moment.',
            'I am checking the numbers, because inventing them sounds like a terrible exit interview.',
            'I have the board in view and my boss in my peripheral nightmares.',
            'I am looking over the status panel instead of the clock for once.',
            'I have found the right clipboard. The other one was my list of complaints about clipboards.',
            'I am checking from the bunker desk, beneath the camera with no sense of personal space.',
            'I have my serious nod ready for whatever the display actually says.',
            'I am reading carefully. My boss files assumptions under reasons to replace me.',
            'I have wiped the crumbs off the desk label so this looks official.',
            'I am looking now. My leisurely posture is a separate administrative issue.',
            'I have put the doodle pad face down and the status panel front and center.',
            'I am checking the readout before silence earns me a visit from management.'
        )
        OperatorCommandLead = @(
            'I have your command in the queue. My boss has my continued employment in his claws.',
            'I am at the command desk, attempting to look like the person they meant to hire.',
            'I have the order noted. The mustard on the clipboard is my own internal process.',
            'I am giving this my attention before my demon boss gives me his.',
            'I have stopped balancing the pen on my nose. Apparently we are working now.',
            'I am keeping the command details in view and the excuses out of them.',
            'I have your request here. My casual nod should not be confused with inner peace.',
            'I am back over the controls, trying not to hook my sleeve on the desk again.',
            'I have put my snack behind the monitor so the camera can admire my dedication.',
            'I am on it from Etherium Command Center, where even the time clock feels predatory.',
            'I have the command in front of me and absolutely no urge to impress the boss personally.',
            'I am paying close attention. It is cheaper than whatever management calls retraining.',
            'I have swapped my relaxed slouch for my official slouch.',
            'I am treating the details carefully. My coffee lid remains a separate failure of judgment.',
            'I have your order on the board. Please do not ask how long my badge has been backward.'
        )
        PlayerRole = $theme[3]
        WorldLabel = $theme[0]
        DangerLabel = $theme[2]
    }
    $extra = [ordered]@{
        StartLead = @(
            'Right. My chair can wait.',
            'Let me move lunch off the [world] checklist.',
            'There goes my carefully scheduled doing-nothing time.',
            'One moment while I look like the assigned operator.',
            'The [tool] manual is open. Strong start for my department.'
        )
        ReadyLead = @(
            'Excellent. Back to looking busy.',
            'That deserves a biscuit from the drawer marked urgent.',
            'A small victory for my continued employment.',
            'Professional nod delivered. Nobody saw me practice it.',
            'Good. My shoulders can come down now.'
        )
        JoinableTip = @(
            'Enjoy [place]. I get to enjoy this chair.',
            'Mind the [threat]. My advice comes from a very safe desk.',
            'Off you go. Someone has to supervise my stationery.',
            'Have fun out there. Please make it sound like I helped.',
            'Your adventure awaits. Mine involves unsticking a drawer.'
        )
        SaveLead = @(
            'The archive checklist gets my good pen.',
            'Paperwork first. Complaining quietly second.',
            'My coffee has been relocated to a less stupid spot.',
            'The [world] records get more care than my timesheet.',
            'Both elbows off the controls. Look at me develop professionally.'
        )
        WaitLead = @(
            'Finally, a task that rewards sitting here.',
            'Plenty of time to lose my pen without leaving the chair.',
            'My most convincing supervisory nod is underway.',
            'This pause has been allocated to staring professionally.',
            'Nobody rush the clock. It has better job protection than me.'
        )
        StopLead = @(
            'Clipboard down. Not an invitation for more paperwork.',
            'That is my cue to look occupied with something unimportant.',
            'Lovely. A little room in the shift for absolutely nothing.',
            'My chair and I will handle the remaining supervision.',
            'The [world] folder goes beside the other future-me problems.'
        )
        RestartLead = @(
            'Checklist open, snack temporarily abandoned.',
            'My official reboot posture involves both feet on the floor.',
            'Let me give this the attention my timesheet claims everything gets.',
            'The [tool] notes are right here beneath the less useful notes.',
            'One procedural lap. Then my chair gets me back.'
        )
        CrashLead = @(
            'Well. That interrupted a very productive stare at the wall.',
            'My biscuit has been placed on emergency standby.',
            'There goes the relaxed posture.',
            'The incident pen comes out. Naturally, it is the silly one.',
            'My clipboard hit the floor before I finished reading that.'
        )
        Caution = @(
            'Worth watching. My feet are on the floor now.',
            'Let us give the [world] readout our actual attention.',
            'The cheerful assumptions can stay in my desk drawer.',
            'One eye on the details. My victory speech can wait.',
            'Best keep the report handy. Mine has already acquired a coffee ring.'
        )
        StatusLead = @(
            'Straight from the [tool] readout, between bites of lunch.',
            'My report, with the doodles mercifully omitted.',
            'The [world] figures get the good clipboard today.',
            'That is what the board says. My opinion is on an unpaid break.',
            'Report delivered. Back to arranging pens by importance.'
        )
        OperatorCrashLead = @(
            'The boss has stopped walking past my desk. He is just standing there now.',
            'My recovery notes are trembling. That would be my hands.',
            'The casual nod is getting harder to maintain.',
            'Apparently my break now has an incident number.',
            'The camera has turned toward me. Terrific.'
        )
        OperatorStandDownLead = @(
            'My hands are off the controls and very available for inspection.',
            'This has reached the part of the shift that ruins lunch.',
            'No heroic button pressing from me. I need the job.',
            'The incident folder is on top. The excuses stay underneath.',
            'My chair suddenly feels like the waiting room outside his office.'
        )
        OperatorBlockedLead = @(
            'That warning gets the final word. My rent depends on restraint.',
            'The button stays untouched. Please note this rare sensible decision.',
            'Even my improvisation has a stopping point.',
            'No shortcut is worth that particular meeting.',
            'My hands are behaving better than my desk organization.'
        )
        OperatorStartupFailLead = @(
            'The success speech has been quietly folded away.',
            'My shoulders have moved somewhere near my ears.',
            'The boot report gets my attention before it gets my boss.',
            'So much for leaning back confidently.',
            'The checklist is open. My appetite has closed.'
        )
        OperatorRestartFailLead = @(
            'My confident nod has been withdrawn pending review.',
            'That is another page in the folder I dread carrying upstairs.',
            'The reboot notes are getting a much less casual reading.',
            'My lunch break appears to have lost the argument.',
            'The boss door is still closed. Small mercies.'
        )
        OperatorOrderLead = @(
            'Right. Let me put the sandwich down.',
            'Got it. My feet are coming off the desk.',
            'There goes my unofficial break.',
            'Consider my attention briefly undivided.',
            'Clipboard located. Under the other clipboard, obviously.'
        )
        OperatorStatusLead = @(
            'Let me look past the doodles at the actual display.',
            'One moment. These glasses were on my head the whole time.',
            'The [world] board has my attention, reluctantly.',
            'Time for the numbers portion of my impressive desk performance.',
            'Let me get the report off the lunch wrapper.'
        )
        OperatorCommandLead = @(
            'Right, back to the controls.',
            'My official work slouch is engaged.',
            'One moment while the snack moves down my priority list.',
            'Consider the clipboard attended to.',
            'The desk has my attention. Briefly, but sincerely.'
        )
        HighPressureLead = @(
            'The overlord has pulled up a chair. Mine no longer feels like a benefit.',
            'My boss is reading over my shoulder. Every letter suddenly matters.',
            'The incident form has a second page now. That is never a friendly development.',
            'My employee badge feels suspiciously temporary.',
            'The boss asked for my full name. He knows my full name.',
            'The horns are reflected in my monitor. Looking elsewhere is not helping.',
            'My cheerful phone voice has left the building without me.',
            'The word probation has appeared in the conversation. Quietly. Somehow worse.',
            'Both hands on the checklist. Neither particularly steady.',
            'The boss has started being polite. Please understand how bad that feels.',
            'My chair is squeaking and every squeak sounds like an exit interview.',
            'The incident folder has room for more pages. My nerves do not.',
            'My signature is going to look like a seismograph.',
            'The camera no longer needs to follow me. I have stopped moving.',
            'My boss is standing between me and the coffee. This is now deeply personal.'
        )
    }
    foreach ($key in $extra.Keys) {
        if ($data.Contains($key)) { $data[$key] = @($data[$key]) + @($extra[$key]) }
        else { $data[$key] = @($extra[$key]) }
    }
    foreach ($key in @($data.Keys)) {
        if ($data[$key] -is [array]) {
            $data[$key] = @($data[$key] | ForEach-Object {
                $_.Replace('[world]', $theme[0]).Replace('[tool]', $theme[1]).Replace('[threat]', $theme[2]).Replace('[role]', $theme[3]).Replace('[place]', $theme[4])
            })
        }
    }
    return $data
}

function _ResolveDiscordFlavorValue {
    param([object]$Value, [string]$PoolKey = '')

    if ($null -eq $Value) { return $null }
    if ($Value -is [string]) { return $Value }
    if ($Value -isnot [System.Collections.IList]) { return $Value }
    $items = @($Value)
    if ($items.Count -eq 0) { return '' }
    if ($items.Count -eq 1) { return $items[0] }
    if ([string]::IsNullOrWhiteSpace($PoolKey)) { return (Get-Random -InputObject $items) }

    # The GUI, monitor, and listener share this history across their runspaces.
    # Standalone message previews use module-local history. No disk writes.
    $history = $script:DiscordVoiceHistory
    if ($script:State) {
        [System.Threading.Monitor]::Enter($script:State.SyncRoot)
        try {
            if (-not $script:State.ContainsKey('DiscordVoiceHistory')) {
                $script:State['DiscordVoiceHistory'] = [hashtable]::Synchronized(@{})
            }
            $history = $script:State.DiscordVoiceHistory
        } finally { [System.Threading.Monitor]::Exit($script:State.SyncRoot) }
    }

    # Track indices rather than rendered text so the same joke cannot repeat
    # immediately just because its game-specific nouns changed. Record only
    # lines actually selected for a message, never every unused flavor pool.
    [System.Threading.Monitor]::Enter($history.SyncRoot)
    try {
        $recent = @()
        if ($history.ContainsKey($PoolKey)) { $recent = @($history[$PoolKey]) }
        $window = [Math]::Min(8, $items.Count - 1)
        $recent = @($recent | Where-Object { $_ -ge 0 -and $_ -lt $items.Count } | Select-Object -Last $window)
        $eligible = @(0..($items.Count - 1) | Where-Object { $_ -notin $recent })
        if ($eligible.Count -eq 0) { $eligible = @(0..($items.Count - 1)) }
        $index = [int](Get-Random -InputObject $eligible)
        $history[$PoolKey] = @(@($recent + $index) | Select-Object -Last $window)
        return $items[$index]
    } finally { [System.Threading.Monitor]::Exit($history.SyncRoot) }
}

function _GetDiscordRecoveryAsideKey {
    param([string]$Event, [hashtable]$Values)

    # Escalate only from supplied recovery evidence, never from unrelated chat
    # activity or a made-up failure counter. Exhausted retries keep stand-down copy.
    if ($Event -notin @('crashed_retry','scheduled_restart_retry')) { return '' }
    $attempt = 0
    $maximum = 0
    if ($Values) {
        [void][int]::TryParse("$($Values.Attempt)", [ref]$attempt)
        [void][int]::TryParse("$($Values.MaxAttempts)", [ref]$maximum)
    }
    if ($attempt -ge 3 -or ($attempt -gt 1 -and $maximum -gt 0 -and $attempt -ge $maximum)) { return 'HighPressureLead' }
    if ($attempt -ge 2) { return 'OperatorCrashLead' }
    return 'CrashLead'
}

function _CompleteDiscordMessage {
    param(
        [string[]]$Templates,
        [object]$Flavor,
        [object]$Tokens,
        [string]$Scope,
        [string]$AsideOverride = '',
        [string]$Readiness = '',
        [hashtable]$DesktopParts
    )

    # The literal first template is a bounded pool identity: custom profile names
    # and unknown event names cannot create an unbounded history dictionary.
    if($DesktopParts -and $DesktopParts.Catalog){
        # Enumerating defaults must never advance the live speaker's history.
        $lines=@()
        $asides=@{}
        foreach($line in $Templates){
            foreach($part in [regex]::Matches($line,'\{([A-Za-z0-9_]+)\}')){
                $name=$part.Groups[1].Value
                if($Flavor[$name] -is [System.Collections.IList]){
                    $asides[$name]=$Flavor[$name]
                    $line=$line.Replace($part.Value,'').Trim()
                }
            }
            $lines+=$line
        }
        $DesktopParts.lines=$lines
        $DesktopParts.asides=$asides
        $DesktopParts.readiness=$Readiness
        return
    }
    $template = _ResolveDiscordFlavorValue -Value $Templates -PoolKey ($Scope + ':template:' + $Templates[0])
    if($null -ne $DesktopParts){$DesktopParts.index=[array]::IndexOf($Templates,$template)}
    $asideKeys = @([regex]::Matches($template, '\{([A-Za-z0-9_]+)\}') | ForEach-Object {
        $key = $_.Groups[1].Value
        if ($Flavor.Keys -contains $key -and $Flavor[$key] -is [System.Collections.IList]) { $key }
    } | Select-Object -Unique)
    if ($asideKeys.Count -gt 1) { throw 'Discord templates must contain at most one character aside.' }
    $aside = ''
    if ($asideKeys.Count -eq 1) {
        $key = $asideKeys[0]
        $template = $template.Replace("{$key}", '').Trim()
        if (-not [string]::IsNullOrWhiteSpace($AsideOverride)) { $key = $AsideOverride }
        $aside = _ResolveDiscordFlavorValue -Value $Flavor[$key] -PoolKey ('flavor:' + $key)
        if($null -ne $DesktopParts){
            $DesktopParts.pool=$key
            $DesktopParts.asideIndex=[array]::IndexOf($Flavor[$key],$aside)
        }
    }
    # Facts (including readiness) always precede the one optional character line.
    $message = _FormatDiscordMessageTemplate -Template $template -Tokens $Tokens
    if($null -ne $DesktopParts){
        $DesktopParts.facts=$message
        $DesktopParts.readiness=$Readiness
        $DesktopParts.aside=$aside
        $DesktopParts.fields=@{}
        foreach($part in [regex]::Matches($template,'\{([A-Za-z0-9_]+)\}')){
            $name=$part.Groups[1].Value
            $DesktopParts.fields[$name]=[string]$Tokens[$name]
        }
    }
    if ($Readiness) { $message += ' ' + $Readiness }
    if ($aside) { $message += ' ' + $aside }
    return $message
}


function _GetDiscordSystemFlavorData {
    $data = [ordered]@{
        AppName = 'Etherium Command Center'
        OnlineLead = @(
            'I am back at the desk. My demon overlord boss noticed the empty chair before payroll did.',
            'I have clocked in with my badge backward and my usual fear of the boss.',
            'I found my headset under the lunch wrapper. Please admire my readiness from a distance.',
            'I am here, looking busy for the bunker camera and hoping that counts.',
            'I have returned to the console. The overlord kept my chair warm in a worrying way.',
            'I am reporting for another shift I would have declined if I enjoyed unemployment.',
            'I have my coffee, my checklist, and the sensation of being watched through concrete.',
            'I am at my post. I nearly saluted the coat rack before I found the camera.',
            'I have put my feet down for the opening inspection. We can all relax when he leaves.',
            'I am clocked in and casually terrified. The company calls that culture.',
            'I have found the microphone. My boss found me first.',
            'I am back in the bunker, where the demon in charge knows exactly how long lunch took.',
            'I have arranged my pens to suggest competence. Please do not look under the desk.',
            'I am on shift again. My resignation letter is still serving as a coaster.',
            'I have made it to my chair without an incident form. The day remains young.'
        )
        OfflineLead = @(
            'I am taking my headset off before my demon boss invents another meeting.',
            'I have my sign-off noted. I would wave, but the cord has caught my sleeve again.',
            'I am stepping away from the radio, very quietly in case the overlord hears relief.',
            'I have left the desk notes visible. My lunch is less presentable.',
            'I am calling this a pause in communications, because my boss reacts badly to the word freedom.',
            'I have hung up the headset. On my own tie, briefly.',
            'I am leaving the microphone alone before my sigh becomes an official statement.',
            'I have put my badge straight for the walk past the boss door.',
            'I am moving away from the comms chair with all the confidence of a probationary employee.',
            'I have my notes ready for the next shift, assuming I still have one.',
            'I am enjoying a moment without requests. Please let management miss this particular moment.',
            'I have put the headset down and immediately misplaced it behind my mug.',
            'I am off the radio for now. The camera, regrettably, does not respect that distinction.',
            'I have signed the desk sheet. The little panic doodle was supposed to be a signature.',
            'I am taking the quiet while it lasts. My boss tends to give quiet additional duties.'
        )
        ReloadUiLead = @(
            'I am tidying the screen because the actual desk is beyond my current courage.',
            'I have found the refresh control. My demon boss has found another reason to stand behind me.',
            'I am giving the dashboard some attention and the coffee stain a strategic blind eye.',
            'I have moved my sandwich out of the camera shot for this display of professionalism.',
            'I am trying to make the board easier to read than my own timesheet.',
            'I have the screen in front of me and a performance review breathing down my neck.',
            'I am watching the dashboard, pretending the smudge is on the glass rather than my glasses.',
            'I have stopped polishing the same corner whenever the boss looks over.',
            'I am paying attention to the display now. The doodle in the margin can wait.',
            'I have put on my maintenance face. It is mostly eyebrows and job insecurity.',
            'I am hovering over the desk in a way I hope suggests technical authority.',
            'I have moved the clipboard so I can see the screen I am paid to watch.',
            'I am at the dashboard, with my elbows finally somewhere sensible.',
            'I have a clear view of the controls and an unfortunately clear view of the boss.',
            'I am concentrating until the camera loses interest in my department.'
        )
        ReloadBotLead = @(
            'I am tending the radio while my demon boss supervises my continued usefulness.',
            'I have untangled the headset from my sleeve. That was my contribution to comms maintenance.',
            'I am watching the connection, trying not to look as nervous as the job makes me.',
            'I have put my snack down beside the comms checklist. That makes this official.',
            'I am back at the radio desk. The boss dislikes unanswered calls and I dislike his office.',
            'I have stopped spinning the microphone around like a tiny office baton.',
            'I am keeping the comms panel in view and my career concerns to myself, mostly.',
            'I have the radio notes here. One is a reminder to stop losing the radio notes.',
            'I am attending to the connection with the grace of a man sitting on his own cable.',
            'I have found the comms procedure behind the takeaway menu.',
            'I am looking busy enough for the camera while actually reading the connection panel.',
            'I have taken my feet off the comms desk. The overlord values these symbolic sacrifices.',
            'I am handling the radio from my usual seat beneath the least friendly security camera.',
            'I have my headset ready and my explanation for the lunch delay unprepared.',
            'I am keeping the comms desk attended. My boss has a grim interpretation of vacant positions.'
        )
        ReloadCommandsLead = @(
            'I am sorting the command binder. My demon boss dislikes finding lunch receipts in procedure.',
            'I have the profile notes in front of me, right way up on the second attempt.',
            'I am checking the command list before the overlord asks me to explain my filing system.',
            'I have located the binder under a smaller, less useful binder.',
            'I am putting the desk paperwork in order while pretending the floor paperwork is intentional.',
            'I have stopped using the command checklist to level my chair.',
            'I am reviewing the profiles with my official pen. The unofficial pen has glitter.',
            'I have found the command pages. The sandwich wrapper looked surprisingly similar at a glance.',
            'I am keeping the binder in camera view so my boss can witness effort without visiting.',
            'I have made space for the command notes by relocating my entire lunch problem.',
            'I am checking the list carefully. My job has enough surprises without inventing commands.',
            'I have my paperwork smile on. It is the expression just before panic.',
            'I am organizing the desk by function instead of how scary each folder looks.',
            'I have put the command sheets together and clipped my cuff to them by accident.',
            'I am dealing with the binder before it becomes evidence in my next review.'
        )
        FullRestartLead = @(
            'I have the full restart checklist and a very personal interest in keeping this job.',
            'I am watching the controls while my demon boss watches the person touching them.',
            'I have moved my lunch away from the desk. Apparently this is the serious bit.',
            'I am following the procedure with both feet on the floor, which feels excessive but wise.',
            'I have my notes ready in case the overlord decides to turn this into an oral exam.',
            'I am at the console, casually dressed for an event that terrifies me professionally.',
            'I have taken the checklist off the wall. It brought a corner of my motivational poster with it.',
            'I am reading the sequence twice. The first pass was mostly worrying about my boss.',
            'I have my hand near the controls and my drink in a less career-threatening location.',
            'I am treating this like a proper procedure despite my desk looking like a lost-property bin.',
            'I have stopped practicing my relieved sigh until there is a reason to use it.',
            'I am standing by the desk. The chair chose this moment to complain louder than me.',
            'I have the restart notes open and the job-search doodles firmly covered.',
            'I am doing my responsible employee impression under very real demonic supervision.',
            'I have straightened my badge for the camera. Please let the rest of this speak for itself.'
        )
    }
    $extra = [ordered]@{
        OnlineLead = @(
            'Headset found. Chair claimed. Another shift survived as far as attendance.',
            'My badge is facing forward on the second attempt.',
            'Present, technically. Enthusiasm is still in the lift.',
            'The desk looks occupied. Let us call that a strong opening.',
            'Another shift beneath the least flattering camera in the bunker.'
        )
        OfflineLead = @(
            'Headset down. Relief kept below microphone level.',
            'My sign-off is legible if nobody inspects it closely.',
            'A little silence for the employee at the noisy desk.',
            'The radio gets a break before I do. Naturally.',
            'My parting wave caught the headset cable. Very dignified.'
        )
        ReloadUiLead = @(
            'Screen first. The physical desk is a separate tragedy.',
            'A fresh view of the same responsibilities.',
            'My cleaning effort is largely electronic today.',
            'The dashboard gets attention. The crumbs can file a request.',
            'One small improvement in my immediate field of avoidance.'
        )
        ReloadBotLead = @(
            'Back to the radio desk and its deeply tangled headset.',
            'My comms checklist was pretending to be a placemat.',
            'The microphone has my attention for professional reasons this time.',
            'Headset on, sandwich strategically out of frame.',
            'My radio voice is ready. My radio posture needs work.'
        )
        ReloadCommandsLead = @(
            'Binder open. Lunch receipt removed from official procedure.',
            'The command pages are winning their argument with the paperclip.',
            'Some light filing under heavy reluctance.',
            'My alphabetical system has temporarily become alphabetical.',
            'The binder gets more attention than my development plan.'
        )
        FullRestartLead = @(
            'Both feet down for the serious checklist.',
            'My snack has been moved beyond accidental elbow range.',
            'The procedure gets my full attention and my least leaky pen.',
            'One careful lap through the controls. No improvisational flourish.',
            'My official concentration face is doing most of the public relations.'
        )
        CommandDeskLead = @(
            'My command binder is enjoying the attention.',
            'The clipboard remains available at this deeply reluctant desk.',
            'Let me keep the paperwork roughly upright.',
            'My professional nod is available at no extra charge.',
            'That gives me time to recover the pen under my chair.',
            'The binder is here. The contents remain more organized than the operator.',
            'My desk has a system. Most of it involves piles.',
            'One administrative moment from your seated representative.',
            'The paperclip has claimed my sleeve again.',
            'My helpful expression is doing its best.',
            'Nothing like a little procedure to interrupt lunch.',
            'The forms get the clean half of my desk.',
            'My customer-service posture lasts about thirty seconds.',
            'The camera can admire my patience for a change.',
            'My supervisor considers all this sitting a suspicious perk.'
        )
        CommandProblemLead = @(
            'That goes in the folder my boss makes me explain.',
            'My confident expression has been set aside.',
            'The details get the clipboard. The panic stays internal.',
            'No inspired improvisation from this desk today.',
            'My rent depends on respecting that distinction.',
            'The warning gets my attention before the overlord does.',
            'My hands are away from the controls and clearly visible.',
            'The sensible decision is getting a rare appearance from me.',
            'My shortcut privileges do not cover this.',
            'Let me keep the facts straight and my excuses elsewhere.',
            'That is quite enough material for one review meeting.',
            'The camera has an excellent view of my restraint.',
            'My job feels safer with that written down.',
            'The boss can have a factual report for once.',
            'My official worried face has clocked in.'
        )
    }
    foreach ($key in $extra.Keys) {
        if ($data.Contains($key)) { $data[$key] = @($data[$key]) + @($extra[$key]) }
        else { $data[$key] = @($extra[$key]) }
    }
    return $data
}

function _FormatDiscordMessageTemplate {
    param(
        [string]$Template,
        [object]$Tokens
    )

    if ([string]::IsNullOrWhiteSpace($Template)) { return '' }

    $text = [regex]::Replace($Template, '\{([A-Za-z0-9_]+)\}', {
        param($m)
        $tokenName = $m.Groups[1].Value
        $hasToken = $false
        if ($Tokens) {
            try {
                $hasToken = ($Tokens.Keys -contains $tokenName)
            } catch {
                $hasToken = $false
            }
        }
        if ($hasToken -and $null -ne $Tokens[$tokenName]) {
            return "$($Tokens[$tokenName])"
        }
        return ''
    })

    $text = $text -replace '\s+\.', '.'
    $text = $text -replace '\s+,', ','
    $text = $text -replace '\s{2,}', ' '
    $text = $text -replace '\|\s+\|', '|'
    return $text.Trim()
}

function New-DiscordGameMessage {
    param(
        [object]$Profile,
        [string]$Event,
        [hashtable]$Values = $null,
        [string]$Prefix = '',
        [hashtable]$DesktopParts
    )

    $gameName = _GetNotificationGameName -Profile $Profile -Prefix $Prefix
    if ($Event -eq 'idle_shutdown' -and $Values -and $Values.ContainsKey('StopState')) {
        $outcome = if ($Values.StopState -eq 'adapter_completed_ownership_clear') {
            'ECC completed the shutdown call and found no remaining tracked resources for this profile.'
        } else {
            'ECC attempted shutdown. Shutdown or cleanup is unconfirmed. Check server status.'
        }
        return "[IDLE SHUTDOWN] $gameName - $($Values.Reason) $outcome"
    }
    if($Event -eq 'joinable' -and $Values -and $Values.ContainsKey('ReadinessKind')){
        $summary=Get-EccReadinessSummary ([string]$Values.ReadinessKind)
        if($summary){return "[READINESS] $gameName - $summary"}
    }
    $flavor = _GetDiscordFlavorData -Profile $Profile -Prefix $Prefix
    $templates = @()

    $eventName = if ($null -ne $Event) { "$Event" } else { '' }

    switch ($eventName.ToLowerInvariant()) {
        'received_start' {
            $templates = @(
                '[RECEIVED] {Requester} start command received for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked me to wake up {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} gave the green light for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} live. {OperatorOrderLead}',
                '[RECEIVED] {Requester} rang the bell for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} kicked off a start for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} told me to bring {GameName} back to the {WorldLabel}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants the {WorldLabel} open again in {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called everyone to the {WorldLabel} in {GameName}. {OperatorOrderLead}'
            )
        }
        'received_stop' {
            $templates = @(
                '[RECEIVED] {Requester} stop command received for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked me to shut down {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called for a clean stop on {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} tucked in for the night. {OperatorOrderLead}',
                '[RECEIVED] {Requester} is winding down {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} ordered a shutdown for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants the {WorldLabel} in {GameName} closed up. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called last round for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked me to dim the lights on {GameName}. {OperatorOrderLead}'
            )
        }
        'received_restart' {
            $templates = @(
                '[RECEIVED] {Requester} restart command received for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} cycled cleanly. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called for a fresh spin on {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} is rebooting {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} back on its feet. {OperatorOrderLead}',
                '[RECEIVED] {Requester} triggered a restart for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} to take one clean lap around the circuit. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked me to cycle the {WorldLabel} for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants the {DangerLabel} clock reset on {GameName}. {OperatorOrderLead}'
            )
        }
        'received_save' {
            $templates = @(
                '[RECEIVED] {Requester} save command received for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked for a save on {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants {GameName} locked in. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called for a fresh save on {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} is banking progress for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} asked me to preserve {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} wants the latest {WorldLabel} state banked for {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} is making sure the {PlayerRole} do not lose their progress in {GameName}. {OperatorOrderLead}',
                '[RECEIVED] {Requester} called for a safety save on {GameName}. {OperatorOrderLead}'
            )
        }
        'received_status' {
            $templates = @(
                '[RECEIVED] {Requester} checking status for {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} asked for the latest status on {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} wants the latest read on {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} pinged me for a {GameName} status check. {OperatorStatusLead}',
                '[RECEIVED] {Requester} is checking the pulse on {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} asked what {GameName} is doing right now. {OperatorStatusLead}',
                '[RECEIVED] {Requester} wants the latest field report from {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} asked me for the current read on the {WorldLabel} in {GameName}. {OperatorStatusLead}',
                '[RECEIVED] {Requester} wants to know how {GameName} is holding together. {OperatorStatusLead}'
            )
        }
        'received_command' {
            $templates = @(
                '[RECEIVED] {Requester} running {Command} for {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} sent {Command} to {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} queued {Command} for {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} wants {Command} run on {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} sent a live command to {GameName}: {Command}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} asked me to push {Command} into {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} fired {Command} into the {WorldLabel} for {GameName}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} sent a command downrange for {GameName}: {Command}. {OperatorCommandLead}',
                '[RECEIVED] {Requester} wants the {PlayerRole} in {GameName} to feel this one: {Command}. {OperatorCommandLead}'
            )
        }
        'starting' {
            $templates = @(
                '[STARTING] {GameName} is starting. {StartLead}',
                '[STARTING] {GameName} launch accepted. {StartLead}',
                '[STARTING] {GameName} is waking up now. {StartLead}',
                '[STARTING] {GameName} is booting. {StartLead}',
                '[STARTING] I have started the boot sequence for {GameName}. {StartLead}',
                '[STARTING] {GameName} is rolling out of bed. {StartLead}',
                '[STARTING] {GameName} is powering in. {StartLead}',
                '[STARTING] {GameName} is on the rise. {StartLead}',
                '[STARTING] I am preparing the {WorldLabel} for {GameName}. {StartLead}',
                '[STARTING] {GameName} is shaking off the dust. {StartLead}',
                '[STARTING] The {WorldLabel} in {GameName} is rumbling awake. {StartLead}',
                '[STARTING] {GameName} got the signal and is booting hard. {StartLead}'
            )
        }
        'online' {
            $templates = @(
                '[STARTING] {GameName} process launched (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is loading (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is working through startup (PID {Pid}). {StartLead}',
                '[STARTING] I launched {GameName} (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} has begun booting (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is preparing its session (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is warming up (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is loading its world (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is still getting situated (PID {Pid}). {StartLead}',
                '[STARTING] I am watching {GameName} boot (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is working through its boot sequence (PID {Pid}). {StartLead}',
                '[STARTING] The {WorldLabel} in {GameName} is loading (PID {Pid}). {StartLead}'
            )
        }
        'joinable' {
            $templates = @(
                '[JOINABLE] {GameName} is ready for players. {JoinableTip}',
                '[JOINABLE] {GameName} is joinable now. {JoinableTip}',
                '[JOINABLE] {GameName} just opened its doors for {PlayerRole}. {JoinableTip}',
                '[JOINABLE] {GameName} is ready for the crew to pile in. {JoinableTip}',
                '[JOINABLE] {GameName} is good to go for {PlayerRole}. {JoinableTip}',
                '[JOINABLE] {GameName} is open for business. {JoinableTip}',
                '[JOINABLE] {GameName} is ready if the {PlayerRole} are. {JoinableTip}',
                '[JOINABLE] {GameName} is clear for drop-in. {JoinableTip}',
                '[JOINABLE] The {WorldLabel} in {GameName} is open again. {JoinableTip}',
                '[JOINABLE] {GameName} is taking visitors. {JoinableTip}',
                '[JOINABLE] {GameName} is ready for boots on the ground. {JoinableTip}',
                '[JOINABLE] {GameName} is signaling all clear for the {PlayerRole}. {JoinableTip}'
            )
        }
        'save_sent' {
            $templates = @(
                '[OK] I sent the save request for {GameName}. {SaveLead}',
                '[OK] The save command for {GameName} has been sent. {SaveLead}',
                '[OK] I have submitted the save request to {GameName}. {SaveLead}',
                '[OK] My save request for {GameName} is sent. {SaveLead}',
                '[OK] I sent {GameName} its save command. {SaveLead}',
                '[OK] The save request is sent for {GameName}. {SaveLead}',
                '[OK] I have sent the request to save {GameName}. {SaveLead}',
                '[OK] My save command has been sent to {GameName}. {SaveLead}',
                '[OK] I have dispatched the save request for {GameName}. {SaveLead}',
                '[OK] The request to save {GameName} has been sent. {SaveLead}',
                '[OK] I sent a save instruction to {GameName}. {SaveLead}',
                '[OK] I have issued the save command for {GameName}. {SaveLead}'
            )
        }
        'saving' {
            $templates = @(
                '[SAVING] I sent the save request for {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] The save command for {GameName} has been sent. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I have submitted the save request to {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] My save request for {GameName} is sent. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I sent {GameName} its save command. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] The save request is sent for {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I have sent the request to save {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] My save command has been sent to {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I have dispatched the save request for {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] The request to save {GameName} has been sent. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I sent a save instruction to {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}',
                '[SAVING] I have issued the save command for {GameName}. I am waiting {WaitSeconds}s before shutdown. {SaveLead}'
            )
        }
        'waiting' {
            $templates = @(
                '[WAITING] {GameName} is waiting {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] {GameName} is pausing {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] {GameName} is taking a {WaitSeconds}s cooldown before shutdown. {WaitLead}',
                '[WAITING] I am giving {GameName} {WaitSeconds}s to settle before shutdown. {WaitLead}',
                '[WAITING] {GameName} is coasting for {WaitSeconds}s before power-down. {WaitLead}',
                '[WAITING] {GameName} has a {WaitSeconds}s quiet window before shutdown. {WaitLead}',
                '[WAITING] {GameName} is riding out a {WaitSeconds}s buffer before the lights go out. {WaitLead}',
                '[WAITING] I am giving the {WorldLabel} in {GameName} {WaitSeconds}s to cool off. {WaitLead}',
                '[WAITING] {GameName} is in final countdown mode for {WaitSeconds}s. {WaitLead}',
                '[WAITING] {GameName} is taking one last quiet lap for {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] I am holding {GameName} at the line for {WaitSeconds}s before the switch flips. {WaitLead}',
                '[WAITING] The {WorldLabel} in {GameName} is sitting in a {WaitSeconds}s cooldown pocket. {WaitLead}'
            )
        }
        'waiting_no_save' {
            $templates = @(
                '[WAITING] {GameName} has no working save command. Waiting {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] {GameName} could not save first, so it is waiting {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] I could not confirm a save path for {GameName}, so it is holding {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] {GameName} is entering a {WaitSeconds}s shutdown buffer because no save command was available. {WaitLead}',
                '[WAITING] {GameName} did not have a safe save route, so I am pausing {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] No save path checked out for {GameName}, so I am riding out {WaitSeconds}s before shutdown. {WaitLead}',
                '[WAITING] {GameName} is on a no-save shutdown buffer for {WaitSeconds}s. {WaitLead}',
                '[WAITING] The save route for {GameName} came up empty, so the shutdown clock is coasting for {WaitSeconds}s. {WaitLead}',
                '[WAITING] I am giving {GameName} one last {WaitSeconds}s grace window because the save command path was not there. {WaitLead}',
                '[WAITING] {GameName} is cooling its heels for {WaitSeconds}s before shutdown because no clean save route answered. {WaitLead}'
            )
        }
        'stopped' {
            $templates = @(
                '[STOPPED] {GameName} stopped safely. {StopLead}',
                '[STOPPED] {GameName} is offline. {StopLead}',
                '[STOPPED] {GameName} powered down cleanly. {StopLead}',
                '[STOPPED] {GameName} tucked in without drama. {StopLead}',
                '[STOPPED] {GameName} is down for now. {StopLead}',
                '[STOPPED] {GameName} closed out safely. {StopLead}',
                '[STOPPED] {GameName} went quiet cleanly. {StopLead}',
                '[STOPPED] {GameName} shut its doors without complaint. {StopLead}',
                '[STOPPED] The {WorldLabel} in {GameName} is closed up for now. {StopLead}',
                '[STOPPED] {GameName} is sleeping cleanly. {StopLead}',
                '[STOPPED] I tucked {GameName} in and the room finally went still. {StopLead}',
                '[STOPPED] {GameName} dropped into a clean quiet state. {StopLead}',
                '[STOPPED] The last activity in {GameName} just blinked out. {StopLead}'
            )
        }
        'restarting' {
            $templates = @(
                '[RESTARTING] {GameName} restart sequence started. {RestartLead}',
                '[RESTARTING] {GameName} is cycling now. {RestartLead}',
                '[RESTARTING] I am running a full restart on {GameName}. {RestartLead}',
                '[RESTARTING] {GameName} is taking the scenic route through a reboot. {RestartLead}',
                '[RESTARTING] {GameName} is going around once more. {RestartLead}',
                '[RESTARTING] {GameName} is entering a clean reboot cycle. {RestartLead}',
                '[RESTARTING] {GameName} is stepping out and coming right back. {RestartLead}',
                '[RESTARTING] I am cycling the {WorldLabel} in {GameName}. {RestartLead}',
                '[RESTARTING] {GameName} is taking one clean lap around the loop. {RestartLead}',
                '[RESTARTING] {GameName} is rebooting with the dust still in the air. {RestartLead}',
                '[RESTARTING] I am pulling {GameName} through another full turn of the wheel. {RestartLead}',
                '[RESTARTING] {GameName} is dropping out and rejoining the fight in one clean cycle. {RestartLead}',
                '[RESTARTING] The {WorldLabel} in {GameName} is taking its scheduled spin through the circuit. {RestartLead}'
            )
        }
        'restarted' {
            $templates = @(
                '[STARTING] {GameName} process relaunched after restart. {StartLead}',
                '[STARTING] {GameName} is booting after restart. {StartLead}',
                '[STARTING] {GameName} is loading after its reboot. {StartLead}',
                '[STARTING] {GameName} is warming up again after restart. {StartLead}',
                '[STARTING] I have relaunched {GameName}. {StartLead}',
                '[STARTING] {GameName} has begun its next boot sequence. {StartLead}',
                '[STARTING] {GameName} is preparing another session after restart. {StartLead}',
                '[STARTING] The {WorldLabel} in {GameName} is loading after restart. {StartLead}',
                '[STARTING] {GameName} is working through the reboot. {StartLead}',
                '[STARTING] {GameName} has reached the loading stage of restart. {StartLead}',
                '[STARTING] I cycled {GameName}; startup is now in progress. {StartLead}',
                '[STARTING] {GameName} is getting situated after the reset. {StartLead}',
                '[STARTING] {GameName} is rebuilding its session after reboot. {StartLead}'
            )
        }
        'restarted_auto' {
            $templates = @(
                '[STARTING] {GameName} process relaunched automatically (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is booting after automatic recovery (PID {Pid}). {StartLead}',
                '[STARTING] I have automatically relaunched {GameName} (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is loading after automatic restart (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is warming up under I recovery (PID {Pid}). {StartLead}',
                '[STARTING] I am watching {GameName} load after recovery (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} has begun its recovery boot (PID {Pid}). {StartLead}',
                '[STARTING] The {WorldLabel} in {GameName} is loading under auto-recovery (PID {Pid}). {StartLead}',
                '[STARTING] I picked {GameName} up; it is still booting (PID {Pid}). {StartLead}',
                '[STARTING] Auto-recovery has launched {GameName} (PID {Pid}). {StartLead}',
                '[STARTING] I dragged {GameName} back into its boot sequence (PID {Pid}). {StartLead}',
                '[STARTING] {GameName} is preparing a session after automatic recovery (PID {Pid}). {StartLead}'
            )
        }
        'autosave_started' {
            $templates = @(
                '[AUTOSAVE STARTED] I am starting the scheduled save request for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] I am beginning the auto-save command cycle for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] The scheduled save request for {GameName} is starting. {SaveLead}',
                '[AUTOSAVE STARTED] I am preparing the scheduled save command for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] I am beginning the scheduled save attempt for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] The auto-save request cycle for {GameName} is beginning. {SaveLead}',
                '[AUTOSAVE STARTED] I am preparing an auto-save request for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] I am starting the save-command routine for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] My scheduled save attempt for {GameName} is starting. {SaveLead}',
                '[AUTOSAVE STARTED] I am getting the scheduled save request ready for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] I am beginning the save-request routine for {GameName}. {SaveLead}',
                '[AUTOSAVE STARTED] My auto-save command cycle for {GameName} is starting. {SaveLead}'
            )
        }
        'autosave_done' {
            $templates = @(
                '[AUTOSAVE SENT] I sent the save request for {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] The save command for {GameName} has been sent. {ReadyLead}',
                '[AUTOSAVE SENT] I have submitted the save request to {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] My save request for {GameName} is sent. {ReadyLead}',
                '[AUTOSAVE SENT] I sent {GameName} its save command. {ReadyLead}',
                '[AUTOSAVE SENT] The save request is sent for {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] I have sent the request to save {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] My save command has been sent to {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] I have dispatched the save request for {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] The request to save {GameName} has been sent. {ReadyLead}',
                '[AUTOSAVE SENT] I sent a save instruction to {GameName}. {ReadyLead}',
                '[AUTOSAVE SENT] I have issued the save command for {GameName}. {ReadyLead}'
            )
        }
        'blocked' {
            $templates = @(
                '[BLOCKED] {GameName} start was blocked. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] {GameName} could not start yet. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] I held {GameName} back for safety. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] {GameName} is staying parked for now. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] {GameName} did not clear the safety check. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] I would not let {GameName} into the {WorldLabel} just yet. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] {GameName} is waiting on the sideline. {Reason} {OperatorBlockedLead}',
                '[BLOCKED] {GameName} hit a red light before launch. {Reason} {OperatorBlockedLead}'
            )
        }
        'startup_failed' {
            $templates = @(
                '[STARTUP FAILED] {GameName} never fully woke up. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} stalled before it was ready. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} launched, but never reached a healthy state. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} tried to stand up and never settled in. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} never made it past the boot phase. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] The {WorldLabel} in {GameName} never stabilized. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} got out of bed and fell right back over. {Reason} {Action} {OperatorStartupFailLead}',
                '[STARTUP FAILED] {GameName} never gave me the all-clear. {Reason} {Action} {OperatorStartupFailLead}'
            )
        }
        'idle_shutdown' {
            $templates = @(
                '[IDLE SHUTDOWN] {GameName} is shutting down from inactivity. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} went quiet too long, so I am powering it down. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} stayed empty long enough that I am closing it up. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} has been idle too long, so I am dimming the lights. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} stayed too quiet, and I am tucking it away. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] The {WorldLabel} in {GameName} has gone cold, so I am closing it down. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] No sign of the {PlayerRole}, so I am shutting {GameName} for now. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} has been all quiet and no motion, so the lights are going out. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] I am folding {GameName} back up because the room stayed empty too long. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] The {PlayerRole} never came back, so I am sealing {GameName} up for now. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] {GameName} sat there too still for too long, so the switch is going down. {Reason} {StopLead}',
                '[IDLE SHUTDOWN] The {WorldLabel} in {GameName} has been dead air long enough that I am closing it down. {Reason} {StopLead}'
            )
        }
        'restart_warning' {
            $templates = @(
                '[RESTART WARNING] {GameName} restart in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] {GameName} will restart in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] I am lining up a restart for {GameName} in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] {GameName} has a scheduled reboot in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] {GameName} is heading toward a restart in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] The {WorldLabel} in {GameName} is getting a scheduled cycle in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] I am calling a maintenance window on {GameName} in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] {GameName} is on the clock for a clean reboot in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] The reboot window for {GameName} opens in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] I am about to walk {GameName} into a restart in {Minutes} minute(s). {PlayerSummary} {Caution}',
                '[RESTART WARNING] The {PlayerRole} in {GameName} have {Minutes} minute(s) before the cycle hits. {PlayerSummary} {Caution}',
                '[RESTART WARNING] {GameName} is staring down a maintenance turn in {Minutes} minute(s). {PlayerSummary} {Caution}'
            )
        }
        'scheduled_restart_started' {
            $templates = @(
                '[SCHEDULED RESTART] {GameName} scheduled restart has begun. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} is entering its scheduled restart cycle. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] I have started the planned restart for {GameName}. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} is cycling on schedule. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} just hit its maintenance window. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] The {WorldLabel} in {GameName} is entering scheduled maintenance. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] I am walking {GameName} through its planned reboot. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} reached the scheduled turn in the cycle. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] I just shoved {GameName} into its maintenance lane. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} is taking its planned pass through the restart tunnel. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] The scheduled reboot window just opened on {GameName}. {PlayerSummary} {RestartLead}',
                '[SCHEDULED RESTART] {GameName} is rolling into its planned refresh cycle now. {PlayerSummary} {RestartLead}'
            )
        }
        'scheduled_restart_done' {
            $templates = @(
                '[STARTING] {GameName} process relaunched after its scheduled restart. {StartLead}',
                '[STARTING] {GameName} is booting after scheduled maintenance. {StartLead}',
                '[STARTING] {GameName} is loading after its planned reboot. {StartLead}',
                '[STARTING] {GameName} has begun startup after scheduled restart. {StartLead}',
                '[STARTING] {GameName} is warming up after maintenance. {StartLead}',
                '[STARTING] The {WorldLabel} in {GameName} is loading after maintenance. {StartLead}',
                '[STARTING] {GameName} is preparing a session after its maintenance lap. {StartLead}',
                '[STARTING] {GameName} is booting after planned downtime. {StartLead}',
                '[STARTING] I have relaunched {GameName} for the next shift. {StartLead}',
                '[STARTING] {GameName} is working through its scheduled boot sequence. {StartLead}',
                '[STARTING] I am watching {GameName} load after planned maintenance. {StartLead}',
                '[STARTING] {GameName} is getting situated after the maintenance cycle. {StartLead}'
            )
        }
        'scheduled_restart_retry' {
            $templates = @(
                '[WARNING] {GameName} needs another scheduled restart recovery try in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} did not come back cleanly, so I am retrying scheduled recovery in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} is still shaky after scheduled restart, so I will try again in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} missed the scheduled recovery landing, and I am teeing up another try in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] The {WorldLabel} in {GameName} did not settle after maintenance, so I am trying again in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} is still wobbling after scheduled restart. Retry in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] I still does not trust the landing on {GameName}, so another recovery pass is queued in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} came back crooked after maintenance, so I am trying the restart recovery again in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] The planned reboot on {GameName} still has loose bolts. Retry in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[WARNING] {GameName} is not settled after the scheduled cycle, so I am taking another swing in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}'
            )
        }
        'scheduled_restart_failed' {
            $templates = @(
                '[WARNING] {GameName} scheduled restart recovery failed after {Attempt} attempt(s). {OperatorStandDownLead}',
                '[WARNING] {GameName} could not recover from its scheduled restart after {Attempt} attempt(s). {OperatorStandDownLead}',
                '[WARNING] I exhausted scheduled restart recovery for {GameName} after {Attempt} attempt(s). {OperatorStandDownLead}',
                '[WARNING] {GameName} never came back from scheduled maintenance after {Attempt} attempt(s). {OperatorStandDownLead}',
                '[WARNING] The {WorldLabel} in {GameName} stayed dark after {Attempt} recovery attempt(s). {OperatorStandDownLead}',
                '[WARNING] {GameName} missed every scheduled recovery landing after {Attempt} try/tries. {OperatorStandDownLead}',
                '[WARNING] The scheduled reboot on {GameName} burned through {Attempt} recovery attempt(s) and still did not stick. {OperatorStandDownLead}',
                '[WARNING] I gave {GameName} every scheduled recovery try it had and the server still would not stand up. {OperatorStandDownLead}',
                '[WARNING] {GameName} stayed sideways through all {Attempt} scheduled recovery attempt(s). {OperatorStandDownLead}',
                '[WARNING] Maintenance ended badly for {GameName}; all {Attempt} scheduled recovery attempt(s) are spent. {OperatorStandDownLead}'
            )
        }
        'crashed_retry' {
            $templates = @(
                '[CRASHED] {GameName} crashed. Restart in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} took a hard fall. Recovery in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} face-planted, but I have a recovery lined up in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} hit the floor. I will try again in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} wiped out, and a restart is queued for {DelaySeconds}s from now (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] Trouble hit the {WorldLabel} in {GameName}. Retry in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} ate a bad bounce, but I am already teeing up recovery in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}',
                '[CRASHED] {GameName} took a bad hit from the {DangerLabel}. Retry in {DelaySeconds}s (attempt {Attempt}/{MaxAttempts}). {CrashLead}'
            )
        }
        'crash_suspended' {
            $templates = @(
                '[WARNING] {GameName} crashed {Count} times this hour. Auto-restart is suspended. {OperatorStandDownLead}',
                '[WARNING] {GameName} hit the crash limit at {Count} this hour. Auto-restart is now suspended. {OperatorStandDownLead}',
                '[WARNING] I am standing down auto-restart for {GameName} after {Count} crashes this hour. {OperatorStandDownLead}',
                '[WARNING] {GameName} has crossed the crash line at {Count} this hour, so I am backing off. {OperatorStandDownLead}',
                '[WARNING] The {WorldLabel} in {GameName} is taking too many hits. Auto-restart is suspended after {Count} crashes. {OperatorStandDownLead}',
                '[WARNING] I am calling a timeout on {GameName} after {Count} crashes this hour. {OperatorStandDownLead}'
            )
        }
        'players_none' {
            $templates = @(
                '[PLAYERS] {GameName} online players: none. {StatusLead}',
                '[PLAYERS] {GameName} is empty right now. {StatusLead}',
                '[PLAYERS] Nobody is in {GameName} at the moment. {StatusLead}',
                '[PLAYERS] {GameName} has no active {PlayerRole} right now. {StatusLead}',
                '[PLAYERS] {GameName} is quiet at the moment. {StatusLead}',
                '[PLAYERS] No {PlayerRole} are roaming the {WorldLabel} in {GameName} right now. {StatusLead}',
                '[PLAYERS] The {WorldLabel} in {GameName} is empty for the moment. {StatusLead}',
                '[PLAYERS] {GameName} is all clear with nobody online. {StatusLead}'
            )
        }
        'players_list' {
            $templates = @(
                '[PLAYERS] {GameName} online players: {Names}. {StatusLead}',
                '[PLAYERS] {GameName} roster right now: {Names}. {StatusLead}',
                '[PLAYERS] {GameName} currently has these {PlayerRole} online: {Names}. {StatusLead}',
                '[PLAYERS] {GameName} roll call: {Names}. {StatusLead}',
                '[PLAYERS] Active in {GameName} right now: {Names}. {StatusLead}',
                '[PLAYERS] Current {PlayerRole} in the {WorldLabel} for {GameName}: {Names}. {StatusLead}',
                '[PLAYERS] The {WorldLabel} in {GameName} currently belongs to: {Names}. {StatusLead}',
                '[PLAYERS] I see these names active in {GameName}: {Names}. {StatusLead}'
            )
        }
        'already_running' {
            $templates = @(
                '[STATUS] {GameName} already has a running process. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] I found an existing {GameName} process. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] {GameName} process is already active. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] {GameName} does not need another process launch. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] I am already tracking the {GameName} process. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] The {GameName} process is still running. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] {GameName} already has a process on the board. Uptime: {Uptime}. {StatusLead}',
                '[STATUS] I kept the existing {GameName} process. Uptime: {Uptime}. {StatusLead}'
            )
        }
        'status_online' {
            $templates = @(
                '[STATUS] {GameName} process is running. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] I found the {GameName} process. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] {GameName} has an active process. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] I am tracking {GameName}. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] {GameName} process is present. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] {GameName} process check passed. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] I detected a running {GameName} process. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] {GameName} process is still running. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}',
                '[STATUS] I can see the {GameName} process. PID {Pid}, uptime {Uptime}. {StatusDetail} {StatusLead}'
            )
        }
        'status_offline' {
            $templates = @(
                '[OFFLINE] {GameName} is offline. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is not running. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is down right now. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is resting. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is currently quiet. {StatusDetail} {StatusLead}',
                '[OFFLINE] The {WorldLabel} in {GameName} is dark right now. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is off the board for the moment. {StatusDetail} {StatusLead}',
                '[OFFLINE] {GameName} is asleep for now. {StatusDetail} {StatusLead}'
            )
        }
        'command_ok' {
            $templates = @(
                '[OK] {GameName} received {Command}. {ReadyLead}',
                '[OK] I sent {Command} to {GameName}. {ReadyLead}',
                '[OK] {Command} went through for {GameName}. {ReadyLead}',
                '[OK] {GameName} accepted {Command}. {ReadyLead}',
                '[OK] {Command} landed on {GameName}. {ReadyLead}',
                '[OK] The {WorldLabel} in {GameName} got the message: {Command}. {ReadyLead}',
                '[OK] I pushed {Command} cleanly into {GameName}. {ReadyLead}',
                '[OK] {GameName} took the command and kept moving. {ReadyLead}'
            )
        }
        'command_error' {
            $templates = @(
                '[ERROR] {GameName} could not run {Command}. {Reason} {Caution}',
                '[ERROR] I failed to push {Command} into {GameName}. {Reason} {Caution}',
                '[ERROR] {Command} did not go through for {GameName}. {Reason} {Caution}',
                '[ERROR] {GameName} rejected {Command} this round. {Reason} {Caution}',
                '[ERROR] The {WorldLabel} in {GameName} did not take {Command}. {Reason} {Caution}',
                '[ERROR] I could not land {Command} on {GameName} cleanly. {Reason} {Caution}'
            )
        }
        'error_start' {
            $templates = @(
                '[ERROR] {GameName} failed to start. {Reason} {OperatorStartupFailLead}',
                '[ERROR] {GameName} did not start cleanly. {Reason} {OperatorStartupFailLead}',
                '[ERROR] {GameName} never got off the launch pad. {Reason} {OperatorStartupFailLead}',
                '[ERROR] I could not get {GameName} into a live state. {Reason} {OperatorStartupFailLead}'
            )
        }
        'error_restart' {
            $templates = @(
                '[ERROR] {GameName} restart failed. {Reason} {OperatorRestartFailLead}',
                '[ERROR] {GameName} could not finish restarting. {Reason} {OperatorRestartFailLead}',
                '[ERROR] The reboot on {GameName} came apart mid-flight. {Reason} {OperatorRestartFailLead}',
                '[ERROR] I could not land the restart for {GameName}. {Reason} {OperatorRestartFailLead}'
            )
        }
        default {
            $templates = @(
                '[INFO] My report for {GameName}, event {EventName}: {Reason} {StatusLead}',
                '[INFO] My update for {GameName} ({EventName}): {Reason} {StatusLead}'
            )
        }
    }

    $tokens = [ordered]@{
        GameName     = $gameName
        Requester    = ''
        Command      = 'that command'
        WaitSeconds  = ''
        DelaySeconds = ''
        Attempt      = ''
        MaxAttempts  = ''
        Minutes      = ''
        Pid          = ''
        Reason       = ''
        EventName    = if ([string]::IsNullOrWhiteSpace($eventName)) { 'update' } else { $eventName }
        Action       = ''
        Count        = ''
        Names        = ''
        Uptime       = ''
        StatusDetail = ''
        PlayerSummary= ''
    }

    foreach ($key in $flavor.Keys) {
        if ($flavor[$key] -isnot [System.Collections.IList]) { $tokens[$key] = $flavor[$key] }
    }
    if ($Values) {
        foreach ($key in $Values.Keys) {
            $tokens["$key"] = $Values[$key]
        }
    }

    if (($tokens.Keys -contains 'StatusDetail') -and [string]::IsNullOrWhiteSpace("$($tokens.StatusDetail)")) {
        $tokens['StatusDetail'] = ''
    }
    if (($tokens.Keys -contains 'PlayerSummary') -and [string]::IsNullOrWhiteSpace("$($tokens.PlayerSummary)")) {
        $tokens['PlayerSummary'] = ''
    }
    if (($tokens.Keys -contains 'Reason') -and [string]::IsNullOrWhiteSpace("$($tokens.Reason)")) {
        $tokens['Reason'] = 'I have no further detail on the report.'
    }

    $readiness = ''
    # A launched process is not proof of joinability. Keep these facts ahead of humor.
    if ($eventName.ToLowerInvariant() -in @('starting','online','restarted','restarted_auto','scheduled_restart_done')) {
        $readiness = 'Wait for my [JOINABLE] report before connecting.'
        if ($Values -and $Values.FromEccButton -eq $true) {
            $readiness = 'ECC Start button pressed. ' + $readiness
        }
    } elseif ($eventName.ToLowerInvariant() -in @('already_running','status_online')) {
        $readiness = 'A running process alone does not confirm readiness; wait for my [JOINABLE] report before connecting.'
    }
    $asideKey = _GetDiscordRecoveryAsideKey -Event $eventName.ToLowerInvariant() -Values $Values
    return (_CompleteDiscordMessage -Templates $templates -Flavor $flavor -Tokens $tokens -Scope 'game' -AsideOverride $asideKey -Readiness $readiness -DesktopParts $DesktopParts)
}

function New-DiscordSystemMessage {
    param(
        [string]$Event,
        [hashtable]$Values = $null,
        [hashtable]$DesktopParts
    )

    $flavor = _GetDiscordSystemFlavorData
    $templates = @()
    $eventName = if ($null -ne $Event) { "$Event" } else { '' }

    switch ($eventName.ToLowerInvariant()) {
        'online' {
            $templates = @(
                '[ON SHIFT] I am back on the radio at {AppName}, settling in at the command desk. {OnlineLead}',
                '[ON SHIFT] I have clocked in at {AppName} and picked up the Discord headset. {OnlineLead}',
                '[ON SHIFT] I am reporting for radio duty from my desk in {AppName}. {OnlineLead}'
            )
        }
        'offline' {
            $templates = @(
                '[OFF SHIFT] I am signing off the radio from {AppName} for now. {OfflineLead}',
                '[OFF SHIFT] I am clocking out of radio duty here in {AppName}. {OfflineLead}',
                '[OFF SHIFT] I am hanging up the Discord headset at my {AppName} desk. {OfflineLead}'
            )
        }
        'reload_ui' {
            $templates = @(
                '[SYSTEM] I am refreshing the dashboard here in {AppName}. {ReloadUiLead}',
                '[SYSTEM] I have the dashboard refresh request at my {AppName} desk. {ReloadUiLead}',
                '[SYSTEM] I am reloading my dashboard view in {AppName}. {ReloadUiLead}'
            )
        }
        'reload_bot' {
            $templates = @(
                '[SYSTEM] I received a request to reload the Discord bot from {AppName}. {ReloadBotLead}',
                '[SYSTEM] I have the Discord bot reload request here in {AppName}. {ReloadBotLead}',
                '[SYSTEM] A Discord bot reload was requested at the {AppName} desk. {ReloadBotLead}'
            )
        }
        'reload_commands' {
            $templates = @(
                '[SYSTEM] I am reloading the commands and profiles here in {AppName}. {ReloadCommandsLead}',
                '[SYSTEM] I have the command and profile reload request at my {AppName} desk. {ReloadCommandsLead}',
                '[SYSTEM] I am refreshing my command and profile list in {AppName}. {ReloadCommandsLead}'
            )
        }
        'full_restart' {
            $templates = @(
                '[SYSTEM] I have a full control-software restart request here in {AppName}. {FullRestartLead}',
                '[SYSTEM] I am starting a full restart of the control software at my {AppName} desk. {FullRestartLead}',
                '[SYSTEM] I am taking the {AppName} control software through a full restart. {FullRestartLead}'
            )
        }
        'help' {
            $templates = @(
                '[HELP] Here is how to use my command desk at {AppName}. {CommandDeskLead}',
                '[HELP] Let me show you how to send requests to my desk in {AppName}. {CommandDeskLead}',
                '[HELP] My quick guide to getting things done through {AppName}. {CommandDeskLead}'
            )
        }
        'commands' {
            $templates = @(
                '[COMMANDS] My command binder from {AppName}. {ReloadCommandsLead}',
                '[COMMANDS] Here are the commands at my {AppName} desk. {ReloadCommandsLead}',
                '[COMMANDS] My current command list from {AppName}. {ReloadCommandsLead}'
            )
        }
        'cooldown' {
            $templates = @(
                '[COOLDOWN] I need you to wait {WaitSeconds}s before using {Command} again. {CommandDeskLead}',
                '[COOLDOWN] I can take {Command} again in {WaitSeconds}s. {CommandDeskLead}',
                '[COOLDOWN] My cooldown for {Command} has {WaitSeconds}s left. {CommandDeskLead}'
            )
        }
        'command_blocked' {
            $templates = @(
                '[BLOCKED] I cannot allow {Command}; that command is blocked. {CommandProblemLead}',
                '[BLOCKED] I have to decline {Command}. It is on the blocked command list. {CommandProblemLead}',
                '[BLOCKED] I cannot run {Command}; the command restrictions block it. {CommandProblemLead}'
            )
        }
        'unknown_profile' {
            $templates = @(
                '[UNKNOWN] I cannot find a game with prefix {GamePrefix}. Available: {Available}. {CommandDeskLead}',
                '[UNKNOWN] My profile list has no entry for {GamePrefix}. Available: {Available}. {CommandDeskLead}',
                '[UNKNOWN] I have no game under prefix {GamePrefix}. Available: {Available}. {CommandDeskLead}'
            )
        }
        'command_error' {
            $templates = @(
                '[ERROR] I could not process that command. Details: {Reason} {CommandProblemLead}',
                '[ERROR] My command attempt failed. Details: {Reason} {CommandProblemLead}',
                '[ERROR] I could not carry out the command. Details: {Reason} {CommandProblemLead}'
            )
        }
        default {
            $templates = @(
                '[SYSTEM] I have an update from my desk in {AppName} ({EventName}): {Reason} {CommandDeskLead}',
                '[SYSTEM] My report from {AppName}, event {EventName}: {Reason} {CommandDeskLead}'
            )
        }
    }

    $tokens = [ordered]@{
        Command = 'that command'
        WaitSeconds = ''
        GamePrefix = ''
        Available = ''
        AppName = $flavor.AppName
        Reason  = ''
        EventName = if ([string]::IsNullOrWhiteSpace($eventName)) { 'update' } else { $eventName }
    }

    foreach ($key in $flavor.Keys) {
        if ($flavor[$key] -isnot [System.Collections.IList]) { $tokens[$key] = $flavor[$key] }
    }
    if ($Values) {
        foreach ($key in $Values.Keys) {
            $tokens["$key"] = $Values[$key]
        }
    }
    if (($tokens.Keys -contains 'Reason') -and [string]::IsNullOrWhiteSpace("$($tokens.Reason)")) {
        $tokens['Reason'] = 'I have no further detail on the report.'
    }

    return (_CompleteDiscordMessage -Templates $templates -Flavor $flavor -Tokens $tokens -Scope 'system' -DesktopParts $DesktopParts)
}

function _Webhook {
    param(
        [string]$Message,
        [switch]$SkipDebugTrace,
        [switch]$PassThru
    )

    if ([string]::IsNullOrWhiteSpace($Message)) {
        if (-not $SkipDebugTrace) {
            _TraceDiscordSendDecision -Action 'skip' -Reason 'blank Discord message was not queued' -SharedState $script:State
        }
        if ($PassThru) { return $false }
        return
    }

    if ($script:State -and $script:State.ContainsKey('WebhookQueue')) {
        $queue=$script:State.WebhookQueue
        if ($PassThru -and $null -eq $queue) {
            Set-EccDiagnosticPublication $script:State ServerManager Unavailable
            return $false
        }
        $queue.Enqueue($Message)
        if (-not $SkipDebugTrace) {
            _TraceDiscordSendDecision -Action 'queue' -Reason 'Discord message queued to shared webhook queue' -Message $Message -SharedState $script:State
        }
        if ($PassThru) { return $true }
        return
    }

    if (-not $SkipDebugTrace) {
        _TraceDiscordSendDecision -Action 'drop' -Reason 'Discord webhook queue was unavailable' -Message $Message -SharedState $script:State
    }
    if ($PassThru) {
        Set-EccDiagnosticPublication $script:State ServerManager Unavailable
        return $false
    }
}

function _GameLog {
    param([string]$Prefix, [string]$Line)
    if ([string]::IsNullOrWhiteSpace($Prefix) -or [string]::IsNullOrWhiteSpace($Line)) { return }
    if ($script:State -and $script:State.ContainsKey('GameLogQueue')) {
        $script:State.GameLogQueue.Enqueue([pscustomobject]@{
            Prefix = $Prefix.ToUpper()
            Line   = $Line
            Path   = ''
            Session = Get-EccUiEventSession $script:State $Prefix.ToUpper()
        })
    }
}

function _GetProfile {
    param([string]$Prefix)
    $p = $Prefix.ToUpper()
    if ($script:State -and $script:State.Profiles -and $script:State.Profiles.ContainsKey($p)) {
        return $script:State.Profiles[$p]
    }
    throw "No profile found for prefix '$Prefix'"
}

function _CoalesceStr {
    param([object]$Value, [string]$Default)
    if ($null -ne $Value -and "$Value".Trim() -ne '') { return "$Value" }
    return $Default
}

function _GetProfileValue {
    param([object]$Profile, [string]$Name, $Default = $null)

    if ($null -eq $Profile -or [string]::IsNullOrWhiteSpace($Name)) { return $Default }

    if ($Profile -is [System.Collections.IDictionary]) {
        if ($Profile.Contains($Name)) { return $Profile[$Name] }
        foreach ($k in $Profile.Keys) {
            if ([string]::Equals("$k", $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $Profile[$k]
            }
        }
    }

    $prop = $Profile.PSObject.Properties |
        Where-Object { [string]::Equals($_.Name, $Name, [System.StringComparison]::OrdinalIgnoreCase) } |
        Select-Object -First 1
    if ($prop) { return $prop.Value }

    return $Default
}

function _NewHytaleResult {
    param(
        [bool]$Success = $true,
        [string]$Message = '',
        [hashtable]$Data = $null,
        [System.Collections.Generic.List[string]]$Logs = $null
    )

    $finalData = @{}
    if ($null -ne $Data) {
        $finalData = $Data
    }

    $finalLogs = @()
    if ($null -ne $Logs) {
        $finalLogs = @($Logs.ToArray())
    }

    return [ordered]@{
        Success = ($Success -eq $true)
        Message = $Message
        Data    = $finalData
        Logs    = $finalLogs
    }
}

function _WriteHytaleLog {
    param(
        [System.Collections.Generic.List[string]]$Logs,
        [string]$Message,
        [string]$Level = 'INFO'
    )

    if ($null -ne $Logs) {
        $Logs.Add("[$Level] $Message") | Out-Null
    }
    try {
        _Log "[Hytale] $Message" -Level $Level
    } catch { }
}

function _GetHytaleInstallRoot {
    param([object]$Profile)

    $folder = ''
    try {
        if ($Profile -is [System.Collections.IDictionary]) {
            if ($Profile.Contains('FolderPath')) {
                $folder = _CoalesceStr $Profile['FolderPath'] ''
            } else {
                foreach ($k in $Profile.Keys) {
                    if ([string]::Equals([string]$k, 'FolderPath', [System.StringComparison]::OrdinalIgnoreCase)) {
                        $folder = _CoalesceStr $Profile[$k] ''
                        break
                    }
                }
            }
        } elseif ($Profile) {
            $prop = $Profile.PSObject.Properties['FolderPath']
            if ($prop) { $folder = _CoalesceStr $prop.Value '' }
        }
    } catch { $folder = '' }

    if (-not [string]::IsNullOrWhiteSpace($folder)) {
        return $folder
    }

    $configRoot = ''
    try {
        if ($Profile -is [System.Collections.IDictionary]) {
            if ($Profile.Contains('ConfigRoot')) {
                $configRoot = _CoalesceStr $Profile['ConfigRoot'] ''
            } else {
                foreach ($k in $Profile.Keys) {
                    if ([string]::Equals([string]$k, 'ConfigRoot', [System.StringComparison]::OrdinalIgnoreCase)) {
                        $configRoot = _CoalesceStr $Profile[$k] ''
                        break
                    }
                }
            }
        } elseif ($Profile) {
            $prop = $Profile.PSObject.Properties['ConfigRoot']
            if ($prop) { $configRoot = _CoalesceStr $prop.Value '' }
        }
    } catch { $configRoot = '' }

    if (-not [string]::IsNullOrWhiteSpace($configRoot)) {
        return $configRoot
    }

    return ''
}

function _GetHytaleDownloaderPath {
    param([object]$Profile)

    $explicit = ''
    try {
        if ($Profile -is [System.Collections.IDictionary]) {
            if ($Profile.Contains('DownloaderPath')) {
                $explicit = _CoalesceStr $Profile['DownloaderPath'] ''
            } else {
                foreach ($k in $Profile.Keys) {
                    if ([string]::Equals([string]$k, 'DownloaderPath', [System.StringComparison]::OrdinalIgnoreCase)) {
                        $explicit = _CoalesceStr $Profile[$k] ''
                        break
                    }
                }
            }
        } elseif ($Profile) {
            $prop = $Profile.PSObject.Properties['DownloaderPath']
            if ($prop) { $explicit = _CoalesceStr $prop.Value '' }
        }
    } catch { $explicit = '' }

    $root = _GetHytaleInstallRoot -Profile $Profile
    if ([string]::IsNullOrWhiteSpace($root)) { return $explicit }
    if(-not ('Ecc.HytaleTransfers' -as [type])){
        Import-Module (Join-Path $script:ModuleRoot 'HytaleManagement.psm1') -DisableNameChecking
    }
    return [Ecc.HytaleTransfers]::DownloaderPath((Split-Path -Parent $script:ModuleRoot),$root,[string]$explicit)
}

function _GetHytaleLatestServerZip {
    param([string]$InstallRoot)

    if ([string]::IsNullOrWhiteSpace($InstallRoot) -or -not (Test-Path -LiteralPath $InstallRoot)) {
        return $null
    }

    $zipFiles = @(Get-ChildItem -LiteralPath $InstallRoot -Filter '*.zip' -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ine 'Assets.zip' } |
        Sort-Object LastWriteTime -Descending)

    if ($zipFiles.Count -eq 0) { return $null }
    return $zipFiles[0]
}

function _ConvertHytaleVersionText {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $trimmed = $Text.Trim()

    if ($trimmed -match '(\d{4}\.\d{2}\.\d{2})-(\w+)') {
        return $Matches[2]
    }

    if ($trimmed -match '(\d+\.\d+\.\d+)') {
        return $Matches[1]
    }

    return $trimmed
}

# Public Hytale helpers retain their result contract; management work runs in its caller's worker.
function _InvokeHytaleManagement {
    param($Action,$Prefix,[hashtable]$Parameters=@{},$OperationContext,$LiveLogQueue)
    try{
        $profile=_GetProfile $Prefix
        if(-not $profile -or -not (_TestProfileGame -Profile $profile -KnownGame Hytale)){throw 'A Hytale profile is required.'}
        Import-Module (Join-Path $PSScriptRoot 'HytaleManagement.psm1')
        Invoke-EccHytaleAction -Action $Action -Profile $profile -Prefix $Prefix -Parameters $Parameters -Operation $OperationContext -LogQueue $LiveLogQueue
    }catch [OperationCanceledException]{throw}catch{_NewHytaleResult -Success $false -Message $_.Exception.Message -Data @{Error=$_.Exception.Message}}
}
function Invoke-HytaleDownloaderCommand {
    param([string]$Prefix,[string]$Arguments='',[string]$Description='Run downloader command',$OperationContext,[Collections.Concurrent.ConcurrentQueue[string]]$LiveLogQueue)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt305750 = [Ecc.Diagnostics]::Begin('function:Invoke-HytaleDownloaderCommand', 'ServerManager.psm1:6409', $null)
        try {
        _InvokeHytaleManagement DownloaderCommand $Prefix @{Arguments=$Arguments} $OperationContext $LiveLogQueue

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt305750, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt305750) }
    }
function Get-HytaleRequiredFilesStatus {
    param([string]$Prefix)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt306082 = [Ecc.Diagnostics]::Begin('function:Get-HytaleRequiredFilesStatus', 'ServerManager.psm1:6421', $null)
        try {
        _InvokeHytaleManagement Files $Prefix

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt306082, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt306082) }
    }
function Get-HytaleServerUpdateStatus {
    param([string]$Prefix,$OperationContext)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt306197 = [Ecc.Diagnostics]::Begin('function:Get-HytaleServerUpdateStatus', 'ServerManager.psm1:6433', $null)
        try {
        _InvokeHytaleManagement ServerCheck $Prefix @{} $OperationContext

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt306197, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt306197) }
    }
function Update-HytaleDownloader {
    param([string]$Prefix,$OperationContext)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt306353 = [Ecc.Diagnostics]::Begin('function:Update-HytaleDownloader', 'ServerManager.psm1:6445', $null)
        try {
        _InvokeHytaleManagement DownloaderUpdate $Prefix @{} $OperationContext

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt306353, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt306353) }
    }
function Update-HytaleServerFiles {
    param([string]$Prefix,[bool]$AutoRestartAfterUpdate=$true,[Collections.Concurrent.ConcurrentQueue[string]]$LiveLogQueue,$OperationContext)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt306515 = [Ecc.Diagnostics]::Begin('function:Update-HytaleServerFiles', 'ServerManager.psm1:6457', $null)
        try {
        _InvokeHytaleManagement ServerUpdate $Prefix @{AutoRestart=$AutoRestartAfterUpdate} $OperationContext $LiveLogQueue

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt306515, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt306515) }
    }

# -----------------------------------------------------------------------------
#  PALWORLD REST API HELPER
# -----------------------------------------------------------------------------
function Test-EccBackupCommand {
    param([string]$Command)
    # Check command boundaries, including multi-line commands. A chat message
    # such as "say backup" is not itself a backup request.
    return $Command -match '(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?backups?(?=[\s;|]|$)'
}

function Test-EccBackupEndpoint {
    param([string]$Endpoint)
    # Reject explicit actions in a route or query, including encoded separators.
    $decoded = [uri]::UnescapeDataString($Endpoint)
    return $decoded -match '(?:^|[/\\?&=;])\s*(?:server\.)?backups?(?=[/\\?#&=;+\s]|$)'
}

function Invoke-PalworldRestRequest {
    param(
        [string]$RestHost,
        [int]$Port,
        [string]$Password,
        [string]$Endpoint,
        [string]$Method = 'GET',
        [object]$Profile,
        [object]$Body = $null,
        [switch]$ReturnMeta,
        [bool]$RetryAlt = $true,
        [guid]$DiagnosticRequestId=[guid]::Empty,
        [ValidateRange(1,2)][int]$DiagnosticAttempt=1,
        [Collections.IDictionary]$RequestEvidence=$null,
        [switch]$DesktopLocal
    )
    $apiOutcome=New-EccApiOutcome palworld $Method $DiagnosticRequestId $DiagnosticAttempt
    $callerEvidenceDelegated=$false
    try{
    if(Test-EccBackupEndpoint $Endpoint){
        $apiOutcome.Outcome='refused'
        if($ReturnMeta){return @{Success=$false;Error='ECC does not request server backups.';Status=$null}}
        return $null
    }
    _Log 'REST request preparation (endpoint withheld).' -Level DEBUG

    $adminPassword = ''
    $authUsed = New-Object 'System.Collections.Generic.List[string]'

    # --- AUTO-LOAD REST PASSWORD FROM INI IF MISSING ---
    if ($DesktopLocal) {
        $RetryAlt=$false
        $adminPassword=$Profile.AdminPassword
    } elseif ($Profile -and $Profile.FolderPath) {

        $iniPath = Join-Path $Profile.FolderPath 'Pal\Saved\Config\WindowsServer\PalWorldSettings.ini'
        _Log 'REST credential configuration lookup (path withheld).' -Level DEBUG

        if (Test-Path $iniPath) {
            try {
                # Palworld stores RESTAPIKey inside OptionSettings=...; parse from raw INI text.
                $iniText = Get-Content -Path $iniPath -Raw

                # AdminPassword (for Basic Auth)
                if ($iniText -match 'AdminPassword\s*=\s*"([^"]+)"') {
                    $adminPassword = $Matches[1].Trim()
                } elseif ($iniText -match 'AdminPassword\s*=\s*([^,\r\n\)]+)') {
                    $adminPassword = $Matches[1].Trim()
                }

                if ($iniText -match 'RESTAPIKey\s*=\s*"([^"]+)"') {
                    $Password = $Matches[1].Trim()
                } elseif ($iniText -match 'RESTAPIKey\s*=\s*([^,\r\n\)]+)') {
                    $Password = $Matches[1].Trim()
                }

                if (-not [string]::IsNullOrWhiteSpace($adminPassword)) {
                    _Log "REST admin password auto-loaded from INI" -Level DEBUG
                }

                if (-not [string]::IsNullOrWhiteSpace($Password)) {
                    _Log "REST password auto-loaded from INI" -Level DEBUG
                }
            }
            catch {
                _Log 'REST credential configuration could not be read.' -Level WARN
            }
        }
    }

    # Some Palworld builds allow unauthenticated local REST when RESTAPIKey is
    # blank. Try the request anyway so readiness is not lost unnecessarily.
    if ([string]::IsNullOrWhiteSpace($Password) -and [string]::IsNullOrWhiteSpace($adminPassword)) {
        _Log 'REST credentials absent; using the existing unauthenticated request policy.' -Level DEBUG
    }

    # Accept the obsolete stock routes without rewriting saved profiles.
    if(_TestProfileGame -Profile $Profile -KnownGame 'Palworld'){
        if($Endpoint -eq '/v1/api/server/info'){$Endpoint='/v1/api/info'}
        elseif($Endpoint -eq '/v1/api/server/shutdown'){$Endpoint='/v1/api/shutdown'}
    }
    # --- BUILD URL ---
    $scheme = [string]$Profile.RestProtocol
    if (!$scheme) { $scheme='http' } # Legacy profiles predate the protocol field.
    if ($scheme -notin 'http','https' -or [Uri]::CheckHostName($RestHost) -eq 'Unknown' -or
        $Port -lt 1 -or $Port -gt 65535 -or !$Endpoint.StartsWith('/')) {
        throw 'Invalid REST destination. Choose HTTP or HTTPS and a valid host and port.'
    }
    $url = "${scheme}://$RestHost`:$Port$Endpoint"
    _Log 'REST request destination prepared (endpoint withheld).' -Level DEBUG

    $bodySent = $null

    function _GetAltPalEndpoint([string]$ep) {
        if ([string]::IsNullOrWhiteSpace($ep)) { return $null }
        $map = @{
            '/v1/api/info'     = '/api/v1/server'
            '/v1/api/players'  = '/api/v1/players'
            '/v1/api/settings' = '/api/v1/settings'
            '/v1/api/metrics'  = '/api/v1/metrics'
            '/v1/api/save'     = '/api/v1/save'
            '/v1/api/shutdown' = '/api/v1/shutdown'
            '/v1/api/stop'     = '/api/v1/stop'
            '/v1/api/announce' = '/api/v1/announce'
            '/v1/api/kick'     = '/api/v1/kick'
            '/v1/api/ban'      = '/api/v1/ban'
            '/v1/api/unban'    = '/api/v1/unban'
            '/api/v1/server'   = '/v1/api/info'
            '/api/v1/players'  = '/v1/api/players'
            '/api/v1/settings' = '/v1/api/settings'
            '/api/v1/metrics'  = '/v1/api/metrics'
            '/api/v1/save'     = '/v1/api/save'
            '/api/v1/shutdown' = '/v1/api/shutdown'
            '/api/v1/stop'     = '/v1/api/stop'
            '/api/v1/announce' = '/v1/api/announce'
            '/api/v1/kick'     = '/v1/api/kick'
            '/api/v1/ban'      = '/v1/api/ban'
            '/api/v1/unban'    = '/v1/api/unban'
        }
        $lower = $ep.ToLowerInvariant()
        if ($map.ContainsKey($lower)) { return $map[$lower] }
        if ($lower.StartsWith('/v1/api/')) { return $lower.Replace('/v1/api/','/api/v1/') }
        if ($lower.StartsWith('/api/v1/')) { return $lower.Replace('/api/v1/','/v1/api/') }
        return $null
    }
    try {
        $headers = @{}
        # Prefer Basic Auth with AdminPassword when available
        if (-not [string]::IsNullOrWhiteSpace($adminPassword)) {
            $basic = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes("admin:$adminPassword"))
            $headers['Authorization'] = "Basic $basic"
            $authUsed.Add('Basic(admin)') | Out-Null
            _Log "REST DEBUG: using Basic auth" -Level DEBUG
        }
        # Also include RESTAPIKey if present (some builds use x-api-key)
        if (-not [string]::IsNullOrWhiteSpace($Password)) {
            $headers['x-api-key'] = $Password
            $authUsed.Add('x-api-key') | Out-Null
            _Log "REST DEBUG: using x-api-key header" -Level DEBUG
        }

        # Preserve the raw roster envelope and HTTP status. Invoke-RestMethod
        # cannot distinguish HTTP 206 and may unwrap empty or singleton arrays.
        $rosterRequest=$Method -eq 'GET' -and $Endpoint -in '/v1/api/players','/api/v1/players'
        if ($ReturnMeta -or $rosterRequest) {
            $apiOutcome.Effective=Get-EccApiMethod $Method
            $apiOutcome.Phase='serialize';$apiOutcome.Preparation='no_body'
            $bodyJson = $null
            if ($Method -ne 'GET') {
                $bodyJson = '{}';$apiOutcome.Preparation='default_body'
                if ($null -ne $Body) {
                    if ($Body -is [string]) {
                        $tmp = $Body.Trim()
                        if (-not [string]::IsNullOrWhiteSpace($tmp)) { $bodyJson = $tmp;$apiOutcome.Preparation='raw_text' }
                    } else {
                        $apiSerializeErrors=@()
                        try { $bodyJson = ($Body | ConvertTo-Json -Compress -Depth 6 -ErrorVariable apiSerializeErrors);$apiOutcome.Preparation=if($apiSerializeErrors.Count -or $null -eq $bodyJson){'serialization_failed'}else{'serialized'} } catch { $bodyJson = '{}';$apiOutcome.Preparation='serialization_fallback' }
                    }
                }
            }

            $bodySent = $bodyJson
            $apiOutcome.Phase='transport';$apiOutcome.Transport='attempted'
            $webOptions=@{MaximumRedirection=0;ErrorAction='Stop'}
            $resp = Invoke-WebRequest -UseBasicParsing -Uri $url -Method $Method -Headers $headers -Body $bodyJson -ContentType 'application/json' -TimeoutSec 5 @webOptions
            $apiHttpStatus=[int]$resp.StatusCode
            if($apiHttpStatus -lt 200 -or $apiHttpStatus -ge 300){throw 'Unexpected REST status.'}
            $apiOutcome.Transport='returned';$apiOutcome.Status=$apiHttpStatus;$apiOutcome.Phase='parse'
            $content = $resp.Content
            if($rosterRequest -and ($apiHttpStatus -ne 200 -or ($resp.Headers -and $resp.Headers['Content-Range']))){
                $apiOutcome.Outcome='refused'
                if($ReturnMeta){return @{Success=$false;Status=$apiHttpStatus;Error='Incomplete player response.'}}
                return $null
            }
            if($rosterRequest -and !$ReturnMeta){
                $apiOutcome.Response='cmdlet_value';$apiOutcome.Outcome='returned';$apiOutcome.Phase='complete'
                return $content
            }
            $parsed = $null
            $apiParseErrors=@()
            try { $parsed = $content | ConvertFrom-Json -ErrorVariable apiParseErrors;$apiOutcome.Response=if($null -eq $content){'unavailable'}elseif($apiParseErrors.Count){'malformed'}elseif([string]::IsNullOrWhiteSpace($content)){'empty'}elseif($null -eq $parsed -and $content.Trim() -ceq 'null'){'null_json'}else{'json'} } catch { $parsed = $null;$apiOutcome.Response=if($null -eq $content){'unavailable'}else{'malformed'} }
            $apiOutcome.Outcome='returned';$apiOutcome.Phase='complete'
            return @{
                Success  = $true
                Status   = $apiHttpStatus
                Body     = $content
                Parsed   = $parsed
                Url      = $url
                Method   = $Method
                BodySent = $bodySent
                AuthUsed = if ($authUsed.Count -gt 0) { $authUsed -join ', ' } else { 'none' }
            }
        } else {
            if ($Method -eq 'GET') {
                $apiOutcome.Effective='GET';$apiOutcome.Preparation='no_body';$apiOutcome.Phase='transport';$apiOutcome.Transport='attempted'
                $resp = Invoke-RestMethod -Uri $url -Method GET -Headers $headers -TimeoutSec 5 -MaximumRedirection 0 -ErrorAction Stop
            }
            else {
                $apiOutcome.Effective='POST';$apiOutcome.Phase='serialize';$apiOutcome.Preparation='default_body'
                $bodyJson = '{}'
                if ($null -ne $Body) {
                    if ($Body -is [string]) {
                        $tmp = $Body.Trim()
                        if (-not [string]::IsNullOrWhiteSpace($tmp)) { $bodyJson = $tmp;$apiOutcome.Preparation='raw_text' }
                    } else {
                        $apiSerializeErrors=@()
                        try { $bodyJson = ($Body | ConvertTo-Json -Compress -Depth 6 -ErrorVariable apiSerializeErrors);$apiOutcome.Preparation=if($apiSerializeErrors.Count -or $null -eq $bodyJson){'serialization_failed'}else{'serialized'} } catch { $bodyJson = '{}';$apiOutcome.Preparation='serialization_fallback' }
                    }
                }
                $apiOutcome.Phase='transport';$apiOutcome.Transport='attempted'
                $resp = Invoke-RestMethod -Uri $url -Method POST -Headers $headers -Body $bodyJson -ContentType 'application/json' -TimeoutSec 5 -MaximumRedirection 0 -ErrorAction Stop
            }
            $apiOutcome.Transport='returned';$apiOutcome.Response='cmdlet_value';$apiOutcome.Outcome='returned';$apiOutcome.Phase='complete'
            return $resp
        }
    }
    catch {
        $err = $_
        $apiOutcome.FailurePhase=$apiOutcome.Phase;$apiOutcome.Failure=Get-EccHttpFailureKind $err;$apiOutcome.Outcome='failed'
        if($apiOutcome.Transport -eq 'attempted'){$apiOutcome.Transport='failed'}
        $status = $null
        $body = ''
        $httpOwner=New-EccHttpResourceScope palworld_error $script:State
        Set-EccHttpPrimary $httpOwner $err
        try {
            $info=Get-EccHttpErrorInfo $httpOwner $err -ReadBody
            $status=$info.Status;$body=$info.Body
            $apiOutcome.Status=$status
        }finally{Complete-EccHttpResourceScope $httpOwner}
        if ($status) { _Log "REST DEBUG: status=$status responseChars=$($body.Length)" -Level DEBUG }

        if ($Method -eq 'GET' -and $status -eq 404 -and (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') -and $RetryAlt) {
            $alt = _GetAltPalEndpoint $Endpoint
            if ($alt -and $alt -ne $Endpoint) {
                $apiOutcome.Outcome='alternate_route';$apiOutcome.Fallback='bounded_alternate'
                Complete-EccApiOutcome $apiOutcome $script:State
                _Log 'Palworld REST alternate route selected after HTTP404 (endpoints withheld).' -Level DEBUG
                $callerEvidenceDelegated=$true
                return Invoke-PalworldRestRequest `
                    -RestHost $RestHost `
                    -Port $Port `
                    -Password $Password `
                    -Endpoint $alt `
                    -Method $Method `
                    -Profile $Profile `
                    -Body $Body `
                    -ReturnMeta:$ReturnMeta `
                    -RetryAlt:$false `
                    -DiagnosticRequestId ([guid]$apiOutcome.Id) `
                    -DiagnosticAttempt 2 `
                    -RequestEvidence $RequestEvidence
            }
        }

        if ($ReturnMeta) {
            return @{
                Success  = $false
                Status   = $status
                Body     = $body
                Error    = "$err"
                Url      = $url
                Method   = $Method
                BodySent = $bodySent
                AuthUsed = if ($authUsed.Count -gt 0) { $authUsed -join ', ' } else { 'none' }
            }
        }
        return $null
    }
    }catch{if($apiOutcome.FailurePhase -eq 'none'){$apiOutcome.FailurePhase=$apiOutcome.Phase;$apiOutcome.Failure=Get-EccHttpFailureKind $_};$apiOutcome.Outcome='threw';throw}
    finally{
        Complete-EccApiOutcome $apiOutcome $script:State
        if($null -ne $RequestEvidence -and -not $callerEvidenceDelegated){
            try{
                $RequestEvidence['Status']=$apiOutcome.Status
                $RequestEvidence['Authentication']=if($apiOutcome.Status -in @(401,403)){'refused'}elseif($apiOutcome.Transport -eq 'returned'){if($authUsed.Count -gt 0){'response_with_credentials'}else{'response_without_credentials'}}else{'unconfirmed'}
            }catch{} # Optional request-local metadata never changes the API contract.
        }
    }
}

# -----------------------------------------------------------------------------
#  SATISFACTORY HTTPS API HELPER
#
#  The Satisfactory dedicated server exposes an HTTPS API on the game port
#  (default 7777).  All requests are POST to https://host:port/api/v1 with
#  a JSON body of {"function":"FunctionName"} plus optional "data":{...}.
#
#  Auth: Bearer token in the Authorization header.
#  TLS:  Self-signed cert — we must bypass cert validation on PS 5.1.
#
#  Setup (one-time):  run  server.GenerateAPIToken  in the server console tab.
#  Paste the printed token into the profile's SatisfactoryApiToken field.
#  OR launch with -ini:Engine:[SystemSettings]:FG.DedicatedServer.AllowInsecureLocalAccess=1
#  and leave SatisfactoryApiToken blank.
# -----------------------------------------------------------------------------
function _GetSatisfactoryApiResponseData {
    param($Response, [string]$Function)

    # Function results are wrapped in the API response's data property.
    $payload = $Response.data
    if ($Response.errorCode) { throw "Satisfactory API returned error: $($Response.errorCode)" }
    if ($Function -eq 'QueryServerState') {
        $countValue = $payload.serverGameState.numConnectedPlayers
        $playerCount = 0
        if ($null -eq $countValue -or
            -not [int]::TryParse([string]$countValue, [ref]$playerCount) -or $playerCount -lt 0) {
            throw 'Satisfactory API response did not contain a valid player count.'
        }
    }
    return $payload
}

function Test-EccSatisfactorySaveCommand {
    param([string]$Command)
    # Authored actions cannot choose a save slot. Only the interactive API
    # parser can turn an explicit operator name into a SaveGame request.
    return $Command -match '(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?save(?:game)?(?=[\s;|]|$)'
}

function Invoke-SatisfactoryApiRequest {
    param(
        [Alias('Host')][string]$Address = '127.0.0.1',
        [int]   $Port      = 7777,
        [string]$Token     = '',
        [string]$Function,
        [hashtable]$Data   = $null,
        [int]   $TimeoutMs = 8000,
        [guid]$DiagnosticRequestId=[guid]::Empty,
        [switch]$DesktopLocal
    )
    $apiOutcome=New-EccApiOutcome satisfactory POST $DiagnosticRequestId
    $apiOutcome.Effective='POST';$apiOutcome.FunctionKind=if($Function -eq 'QueryServerState'){'state_query'}else{'other'}
    try{
    $apiOutcome.Phase='setup'

    $Function=$Function.Trim()
    if(Test-EccBackupCommand $Function){
        $apiOutcome.Outcome='refused'
        return @{Success=$false;Error='ECC does not request server backups.';Status=$null}
    }
    if($Function -match '^(?:server\.)?save(?:game)?$'){
        if($Data.SaveName -isnot [string] -or [string]::IsNullOrWhiteSpace($Data.SaveName) -or $Data.SaveName -match '<saveName>'){
            $apiOutcome.Outcome='refused'
            return @{Success=$false;Error='Choose a save name before sending SaveGame.';Status=$null}
        }
        $Function='SaveGame'
        $Data=@{SaveName=$Data.SaveName}
    }
    if($Function -notmatch '^[A-Za-z0-9_.]+$' -or
       ($Data.Command -and ((Test-EccBackupCommand $Data.Command) -or (Test-EccSatisfactorySaveCommand $Data.Command)))){
        $apiOutcome.Outcome='refused'
        return @{Success=$false;Error='Use a single API function. Send named saves directly with SaveGame.';Status=$null}
    }

    # PS 5.1 does not support -SkipCertificateCheck on Invoke-RestMethod (PS 7+ only).
    # This HttpWebRequest path supports Satisfactory's self-signed default.
    # The existing permissive policy is process-wide until restored in finally.
    # A returned callback does not prove server identity or request isolation.
    # We compile the bypass class once (guarded by type check) so repeated calls are cheap.
    if(-not ('SFCertBypass' -as [type])){
        Add-Type -ErrorAction Stop @"
using System.Net;
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
public class SFCertBypass : ICertificatePolicy {
    public bool CheckValidationResult(
        ServicePoint sp, X509Certificate cert,
        WebRequest req, int error) { return true; }
}
"@
    }

    $url = "https://${Address}:${Port}/api/v1"

    # Build JSON body: {"function":"FunctionName","data":{...}}
    # data field is omitted entirely when empty — some SF API functions reject
    # an empty data object and expect the field to be absent.
    $bodyObj = [ordered]@{ 'function' = $Function }
    if ($null -ne $Data -and $Data.Count -gt 0) {
        $bodyObj['data'] = $Data
    }
    $apiOutcome.Phase='serialize';$apiOutcome.Preparation='serialized'
    $apiSerializeErrors=@()
    $bodyJson = $bodyObj | ConvertTo-Json -Compress -Depth 5 -ErrorVariable apiSerializeErrors
    if($apiSerializeErrors.Count -gt 0 -or $null -eq $bodyJson){$apiOutcome.Preparation='serialization_failed';$apiOutcome.FailurePhase='serialize';$apiOutcome.Failure='other'}

    _Log 'SF API: POST preparation complete (endpoint/function withheld).' -Level DEBUG

    $apiOutcome.Phase='setup'
    $prevPolicy = [System.Net.ServicePointManager]::CertificatePolicy
    $httpOwner=New-EccHttpResourceScope satisfactory_api $script:State
    try {
        # Swap in the bypass policy just for this call
        [System.Net.ServicePointManager]::CertificatePolicy = [SFCertBypass]::new()

        $req                  = [System.Net.HttpWebRequest]::Create($url)
        $req.Method           = 'POST'
        $req.ContentType      = 'application/json'
        $req.Timeout          = $TimeoutMs
        $req.ReadWriteTimeout = $TimeoutMs
        $req.AllowAutoRedirect=$false
        if($DesktopLocal){$req.Proxy=$null}

        if (-not [string]::IsNullOrWhiteSpace($Token)) {
            $req.Headers['Authorization'] = "Bearer $Token"
        }

        $bodyBytes         = [System.Text.Encoding]::UTF8.GetBytes($bodyJson)
        $apiOutcome.Phase='write'
        $req.ContentLength = $bodyBytes.Length
        $stream            = $req.GetRequestStream()
        Add-EccHttpResource $httpOwner requestStream $stream
        $stream.Write($bodyBytes, 0, $bodyBytes.Length)
        Close-EccHttpResource $httpOwner requestStream -ThrowOnFailure

        $apiOutcome.Phase='transport';$apiOutcome.Transport='attempted'
        $resp   = $req.GetResponse()
        $apiOutcome.Transport='returned'
        Add-EccHttpResource $httpOwner response $resp
        $statusCode = $null
        try { $statusCode = [int]$resp.StatusCode } catch { }
        $apiOutcome.Status=$statusCode;$apiOutcome.Phase='read'
        if($statusCode -lt 200 -or $statusCode -ge 300){throw 'Unexpected API status.'}
        $responseStream=$resp.GetResponseStream();Add-EccHttpResource $httpOwner responseStream $responseStream
        $reader = New-EccHttpResourceReader $httpOwner reader $responseStream
        $text   = $reader.ReadToEnd()
        $apiOutcome.Phase='resource_close'
        Close-EccHttpResource $httpOwner reader -ThrowOnFailure
        Close-EccHttpResource $httpOwner responseStream -ThrowOnFailure
        Close-EccHttpResource $httpOwner response -ThrowOnFailure

        # 204 No Content is success with no body (Shutdown, SaveGame return this)
        $parsed = $null
        $apiOutcome.Phase='parse';$apiOutcome.Response='empty'
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $apiParseErrors=@()
            try { $parsed = $text | ConvertFrom-Json -ErrorVariable apiParseErrors;$apiOutcome.Response=if($apiParseErrors.Count){'malformed'}elseif($null -eq $parsed -and $text.Trim() -ceq 'null'){'null_json'}else{'json'} } catch { $parsed = $text;$apiOutcome.Response='malformed' }
        }

        $apiOutcome.Phase='schema'
        $payload = _GetSatisfactoryApiResponseData -Response $parsed -Function $Function
        if($Function -eq 'QueryServerState'){$apiOutcome.Schema='validated'}
        $apiOutcome.Outcome='returned';$apiOutcome.Phase='complete'
        _Log 'SF API request helper returned (game action unverified).' -Level DEBUG
        return @{ Success = $true; Data = $payload; Raw = $text; Status = $statusCode }
    }
    catch {
        $apiPrimary=$_;Set-EccHttpPrimary $httpOwner $apiPrimary
        $apiOutcome.Outcome='failed';if($apiOutcome.FailurePhase -eq 'none'){$apiOutcome.FailurePhase=$apiOutcome.Phase;$apiOutcome.Failure=Get-EccHttpFailureKind $apiPrimary}
        if($apiOutcome.Phase -eq 'schema'){$apiOutcome.Schema='rejected'}
        if($apiOutcome.Transport -eq 'attempted'){$apiOutcome.Transport='failed'}
        $status = $null
        $errBody = ''
        $info=Get-EccHttpErrorInfo $httpOwner $apiPrimary -ReadBody
        $status=$info.Status;$errBody=$info.Body
        if($null -ne $status){$apiOutcome.Status=$status}

        return @{ Success = $false; Data = $null; Error = "$apiPrimary"; Status = $status }
    }
    finally {
        Complete-EccHttpResourceScope $httpOwner
        # Always restore the previous cert policy
        $apiOutcome.Phase='policy_restore'
        [System.Net.ServicePointManager]::CertificatePolicy = $prevPolicy
    }
    }catch{if($apiOutcome.FailurePhase -eq 'none'){$apiOutcome.FailurePhase=$apiOutcome.Phase;$apiOutcome.Failure=Get-EccHttpFailureKind $_};$apiOutcome.Outcome='threw';throw}
    finally{Complete-EccApiOutcome $apiOutcome $script:State}
}

# -----------------------------------------------------------------------------
#  STATUS
# -----------------------------------------------------------------------------
function _GetServerLifecycleGate {
    param([string]$Prefix)
    [Threading.Monitor]::Enter($script:State.SyncRoot)
    try {
        if(-not $script:State.ServerLifecycleGates){$script:State.ServerLifecycleGates=[hashtable]::Synchronized(@{})}
        $key=$Prefix.ToUpperInvariant()
        if(-not $script:State.ServerLifecycleGates[$key]){$script:State.ServerLifecycleGates[$key]=[object]::new()}
        return $script:State.ServerLifecycleGates[$key]
    } finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
}

function Get-EccOwnedGameView {
    param($Owner,$Entry,$Profile,[string]$Prefix,[object[]]$Members)
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $view=Get-EccOwnedGameRoles $Owner $Entry $Profile $Prefix $Members
    if([object]::ReferenceEquals($Entry.DesktopRoleView,$view)){return $view}
    if($view.Games.Count){$Entry.DesktopObservedGame=$true}
    $Entry.DesktopRoleView=$view
    if($script:State.DesktopRoleNotice){
        & $script:State.DesktopRoleNotice $Prefix $view $timer.Elapsed.TotalMilliseconds
    }
    return $view
}

function Test-EccDesktopShutdownTarget {
    param([string]$Prefix,$Profile,$Entry)
    if(!$script:State.DesktopTrackLaunch){return $true}
    $binding=$script:State.PriorityLaunchJobs[$Prefix+':Server']
    if(!$binding -or !$Entry -or ![object]::ReferenceEquals($Entry,$script:State.RunningServers[$Prefix])){
        throw [IO.InvalidDataException]::new('Server identity changed. No command sent.')
    }
    $members=@($binding.Owner.Snapshot())
    $view=Get-EccOwnedGameView $binding.Owner $Entry $Profile $Prefix $members
    if(!$members.Count -or $view.Pending){return $false}
    if(!$view.Games.Count){throw [IO.InvalidDataException]::new('Game process not verified. Check the launcher before sending another command.')}
    $identity=($view.Games|ForEach-Object {"$($_.Pid):$($_.StartedUtc)"}|Sort-Object) -join ','
    $guard=$Entry.DesktopAutomaticGuard
    if($guard){
        $now=[datetime]::UtcNow
        $r=$Entry.DesktopRoster
        if(!$Entry.DesktopReadyConfirmed -or !$r -or ![object]::ReferenceEquals($guard.Roster,$r) -or
           $identity -cne $guard.Identity -or $r.Observed -ne $guard.Observed -or $guard.Count -ne $r.Count -or
           $r.Observed -lt $now.AddSeconds(-15) -or $r.Observed -gt $now -or $r.Until -le $now -or
           ($Entry.DesktopActivityAt -and $Entry.DesktopActivityAt -ge $r.Observed) -or
           ($Profile.KnownGame -eq 'Hytale' -and !(Test-EccHytaleJoinable $script:State $Prefix))){
            throw [IO.InvalidDataException]::new('The automatic shutdown check expired or changed. Refresh the roster before retrying.')
        }
    }
    if($Entry.DesktopStopIdentity -and $Entry.DesktopStopIdentity -cne $identity){
        throw [IO.InvalidDataException]::new('Server identity changed during shutdown. No command sent to replacement game.')
    }
    if($Entry.ShutdownIssue){throw [IO.InvalidDataException]::new('Previous shutdown remains unresolved. Check the server console. No stop was repeated.')}
    return $true
}

function _GetNativeServerStatus {
    param([string]$Prefix,[switch]$RetainExitedEntry)
    $gate=_GetServerLifecycleGate $Prefix
    [Threading.Monitor]::Enter($gate)
    try {
    $prefix=$Prefix.ToUpperInvariant()
    $binding=if($script:State.PriorityLaunchJobs){$script:State.PriorityLaunchJobs[$prefix+':Server']}else{$null}
    if(-not $binding){return $null}
    $owner=$binding.Owner
    $tracked=$script:State.RunningServers[$prefix]
    if($tracked -and $binding.RuntimeEntry -and ![object]::ReferenceEquals($tracked,$binding.RuntimeEntry)){
        throw 'The tracked server changed after launch. Retained the job and replacement entry for review.'
    }
    if($owner -isnot [Ecc.PriorityLaunchJob] -or $owner.IsDisposed){throw "Invalid native ownership for $prefix; server tracking retained."}
    if($owner.RootProcess.Id -ne $binding.Pid -or $owner.RootStartedUtc -ne $binding.StartedUtc){throw "Native ownership identity mismatch for $prefix; tracking retained."}
    $members=@($owner.Snapshot())
    if(-not $members.Count){
        if($script:State.DesktopTrackLaunch -and $script:State.RunningServers[$prefix]){
            $null=Get-EccOwnedGameView $owner $script:State.RunningServers[$prefix] $script:State.Profiles[$prefix] $prefix $members
        }
        _StopCapturedOutput -Prefix $prefix
        Stop-EccPriorityLaunchJob -SharedState $script:State -Prefix $prefix -Source Server
        $entry=$script:State.RunningServers[$prefix]
        if($entry -and $entry.Process -is [IDisposable] -and -not [object]::ReferenceEquals($entry.Process,$owner.RootProcess)){$entry.Process.Dispose()}
        if($script:State.StdinHandles.ContainsKey($prefix)){$script:State.StdinHandles.Remove($prefix)}
        if($RetainExitedEntry -and $entry){$entry.NativeExitObserved=$true}
        else{$script:State.RunningServers.Remove($prefix);_ClearServerSessionCaches -Prefix $prefix -SharedState $script:State}
        return @{Running=$false;Pid=$null;StartTime=$null}
    }
    $entry=$script:State.RunningServers[$prefix]
    if(-not $entry){
        $entry=if($binding.RuntimeEntry){$binding.RuntimeEntry}else{@{Pid=$binding.Pid;Process=$owner.RootProcess;StartTime=[datetime]::new($binding.StartedUtc,[DateTimeKind]::Utc).ToLocalTime();ServerLogPath=[string]$script:State.Profiles[$prefix].ServerLogPath}}
        $script:State.RunningServers[$prefix]=$entry
    }
    if($script:State.DesktopTrackLaunch){
        $view=Get-EccOwnedGameView $owner $entry $script:State.Profiles[$prefix] $prefix $members
        if(!$view.Games.Count -and !$view.Pending){
            return @{Running=$true;RunningKnown=$false;LauncherStarting=$view.LauncherStarting;Pid=$null;StartTime=$entry.StartTime}
        }
        # Preserve an owned session PID. When its launcher exits, only the
        # verified game can replace it, even if a helper has a lower PID.
        $members=$view.Games
    }
    $current=$entry.Process
    $valid=$false
    if($current){try{
        $birth=$current.StartTime.ToUniversalTime().Ticks;$birth-=$birth%10L
        $valid=$current.Id -eq $entry.Pid -and !$current.HasExited -and $current.Id -in $members.Pid -and $owner.VerifyMember($current.Id,$birth)
    }catch{$valid=$false}}
    if(-not $valid){
        $preferred=[string]$script:State.Profiles[$prefix].ProcessName
        $candidates=[Collections.Generic.List[object]]::new()
        $chosen=$null;$retained=$false
        try {
        foreach($member in $members){
            $candidate=$null
            try {
                $candidate=[Diagnostics.Process]::GetProcessById($member.Pid);[void]$candidate.Handle
                $birth=$candidate.StartTime.ToUniversalTime().Ticks;$birth-=$birth%10L
                if($birth -ne $member.StartedUtc -or -not $owner.VerifyMember($member.Pid,$birth)){continue}
                if($candidate.ProcessName -eq 'conhost'){continue}
                $candidates.Add($candidate);$candidate=$null
            } catch [ArgumentException] { } finally {if($candidate){$candidate.Dispose()}}
        }
        $chosen=$candidates | Sort-Object @{Expression={if($_.ProcessName -eq $preferred){0}else{1}}},Id | Select-Object -First 1
        if($chosen){
            if($current -is [IDisposable] -and -not [object]::ReferenceEquals($current,$owner.RootProcess)){$current.Dispose()}
            $entry.Process=$chosen;$entry.Pid=$chosen.Id
            $retained=$true
        }
        } finally {foreach($candidate in $candidates){if(-not $retained -or -not [object]::ReferenceEquals($candidate,$chosen)){$candidate.Dispose()}}}
    }
    if(!$valid -and !$retained -and (!$script:State.DesktopTrackLaunch -or !$view.Pending)){
        return @{Running=$true;RunningKnown=$false;Pid=$null;StartTime=$entry.StartTime}
    }
    return @{Running=$true;Pid=$entry.Pid;StartTime=$entry.StartTime;Uptime=(Get-Date)-$entry.StartTime}
    } finally {[Threading.Monitor]::Exit($gate)}
}

function _GetNativeStopIdentities {
    param([Ecc.PriorityLaunchJob]$Owner)
    foreach($member in $Owner.Snapshot()){
        $process=$null
        try {
            $process=[Diagnostics.Process]::GetProcessById($member.Pid);[void]$process.Handle
            $exact=$process.StartTime.ToUniversalTime().Ticks;$normalized=$exact-($exact%10L)
            if(!$process.HasExited -and $normalized -eq $member.StartedUtc -and $Owner.VerifyMember($member.Pid,$normalized)){
                # Legacy stop guards use exact Process.StartTime ticks, not metrics precision.
                @{Pid=[int]$member.Pid;StartedUtc=[long]$exact}
            }
        } catch [ArgumentException] { } finally {if($process){$process.Dispose()}}
    }
}

function Get-ServerStatus {
    param([string]$Prefix)
    $lease=_EnterServerDiscovery status;$scope=$lease.Scope;$discoveryResult=$null
    try{
    $prefix  = $Prefix.ToUpper()
    $profile = _GetProfile $prefix

    if($script:State.FailedPriorityLaunches -and $script:State.FailedPriorityLaunches[$prefix+':Server']){
        $scope.Uncertain=$true;$scope.Decision='unconfirmed'
        $discoveryResult=@{Running=$false;Pid=$null;StartTime=$null};return $discoveryResult
    }

    $nativeStatus=_GetNativeServerStatus $prefix
    if($null -ne $nativeStatus){
        if($nativeStatus.RunningKnown -eq $false){$scope.Uncertain=$true}
        $scope.Decision='native_adapter';$discoveryResult=$nativeStatus;return $discoveryResult
    }
    if($script:State.RunningServers[$prefix].NativeExitObserved){
        $script:State.RunningServers.Remove($prefix)
        _ClearServerSessionCaches -Prefix $prefix -SharedState $script:State
        $scope.Decision='native_adapter';$discoveryResult=@{Running=$false;Pid=$null;StartTime=$null};return $discoveryResult
    }

    if (-not $script:State.RunningServers.ContainsKey($prefix)) {
        try {
            [void](Sync-RunningServersFromProcesses -SharedState $script:State)
        } catch {
            $scope.Uncertain=$true
            _LogThrottled -Key "SyncRunningServers::GetStatus::${prefix}" -Msg "[$($profile.GameName)] Failed to sync running servers while checking status: $($_.Exception.Message)" -Level WARN -WindowSeconds 30
        }
    }

    if (-not $script:State.RunningServers.ContainsKey($prefix)) {
        $scope.Decision=if($scope.Uncertain){'unconfirmed'}else{'not_observed'}
        if($scope.Uncertain){_SetDiscoveryRuntimeUnconfirmed $prefix $script:State}
        $discoveryResult=@{Running=$false;Pid=$null;StartTime=$null};return $discoveryResult
    }

    $entry = $script:State.RunningServers[$prefix]

    # ── Check the stored PID first ──────────────────────────────────────────
    $proc = $null
    $scope.Phase='process_lookup';_DiscoveryCount process_reads
    try {
        $proc = Get-Process -Id $entry.Pid -ErrorAction Stop
        if($proc -and !$proc.HasExited -and !(_TestTrackedServerProcess $script:State $prefix $entry $proc)){
            _DiscoveryCount identity_failed -Uncertain
            if($proc -is [IDisposable] -and ![object]::ReferenceEquals($proc,$entry.Process)){$proc.Dispose()}
            $proc=$null
        }
    } catch {
        $proc = $null
        if(Test-EccExpectedProcessMiss $_){_DiscoveryCount expected_missing}else{_DiscoveryCount process_failed -Uncertain}
    }

    # ── If the launcher PID is gone, try finding the real game process by name ──
    # This handles the case where the server was launched via cmd.exe /c bat:
    # cmd.exe exits after starting the game, so its PID disappears even though
    # the game is still running.
    if ($null -eq $proc -or $proc.HasExited) {
        $gameProc = if(!$scope.Uncertain){_FindLiveProcessForProfile -Profile $profile}
        if ($null -ne $gameProc -and -not $gameProc.HasExited) {
            # A partial observation cannot replace the tracked object.
            $effectiveStartTime=$gameProc.StartTime
            if($scope.Uncertain -or !$effectiveStartTime -or
                ![object]::ReferenceEquals($script:State.RunningServers[$prefix],$entry) -or
                (_TestForeignServerPid $script:State $prefix $gameProc.Id)){
                _DiscoveryCount retained_uncertain -Uncertain
                $scope.Decision='unconfirmed'
                $discoveryResult=@{Running=$true;Pid=$gameProc.Id;StartTime=$effectiveStartTime}
                return $discoveryResult
            }

            # Update the stored PID to the real game process so future checks work.
            $script:State.RunningServers[$prefix] = @{
                Pid           = $gameProc.Id
                StartTime     = $effectiveStartTime
                Process       = $gameProc
                ServerLogPath = $entry.ServerLogPath
            }
            $scope.Decision='observed_candidate'
            if(-not $scope.Uncertain){_SetDiscoveryRuntimeUnconfirmed $prefix $script:State -Recovered}
            $discoveryResult=@{
                Running   = $true
                Pid       = $gameProc.Id
                StartTime = $effectiveStartTime
                Uptime    = (Get-Date) - $effectiveStartTime
            }
            return $discoveryResult
        }
        if($scope.Uncertain){
            $scope.Decision='unconfirmed';_DiscoveryCount retained_uncertain
            _SetDiscoveryRuntimeUnconfirmed $prefix $script:State
            $discoveryResult=@{Running=$false;Pid=$entry.Pid;StartTime=$entry.StartTime};return $discoveryResult
        }
        # The completed lookup did not observe a compatible process. This is
        # discovery evidence, not independent proof of process-tree exit.
        $script:State.RunningServers.Remove($prefix)
        _DiscoveryCount removed_entries;$scope.Decision='not_observed'
        _ClearServerSessionCaches -Prefix $prefix -SharedState $script:State
        $discoveryResult=@{Running=$false;Pid=$null;StartTime=$null};return $discoveryResult
    }

    $scope.Decision='observed_candidate'
    if(-not $scope.Uncertain){_SetDiscoveryRuntimeUnconfirmed $prefix $script:State -Recovered}
    $discoveryResult=@{
        Running   = $true
        Pid       = $proc.Id
        StartTime = $entry.StartTime
        Uptime    = (Get-Date) - $entry.StartTime
    }
    return $discoveryResult
    }catch{$scope.Outcome='failed';$scope.Uncertain=$true;throw}
    finally{
        if($scope.Uncertain -and $prefix){_SetDiscoveryRuntimeUnconfirmed $prefix $script:State}
        _ExitServerDiscovery $lease $script:State $discoveryResult $prefix
    }
}

# The monitor uses its existing PID lookup and launcher fallback exactly once.
# Uncertainty retains tracking and cannot authorize crash recovery.
function _ObserveLegacyServerLiveness($Entry,$Profile,$NativeStatus,$SharedState) {
    $lease=_EnterServerDiscovery monitor;$scope=$lease.Scope;$result=$null
    try{
        if($null -ne $NativeStatus){
            if($NativeStatus.RunningKnown -eq $false){$scope.Uncertain=$true}
            $scope.Decision='native_adapter';$result=@{Running=[bool]$NativeStatus.Running};return $result
        }
        $proc=$null;$scope.Phase='process_lookup';_DiscoveryCount process_reads
        try{$proc=Get-Process -Id $Entry.Pid -ErrorAction Stop}
        catch{if(Test-EccExpectedProcessMiss $_){_DiscoveryCount expected_missing}else{_DiscoveryCount process_failed -Uncertain}}
        if($proc -and !$proc.HasExited -and !(_TestTrackedServerProcess $SharedState $Profile.Prefix $Entry $proc)){
            _DiscoveryCount identity_failed -Uncertain;_SetDiscoveryRuntimeUnconfirmed $Profile.Prefix $SharedState
            $scope.Decision='unconfirmed';$result=@{Running=$false};return $result
        }
        if($proc -and -not $proc.HasExited){$scope.Decision='observed_candidate';_SetDiscoveryRuntimeUnconfirmed $Profile.Prefix $SharedState -Recovered;$result=@{Running=$true};return $result}
        $gameProc=_FindLiveProcessForProfile -Profile $Profile
        if($gameProc){$scope.Decision='observed_candidate';if(-not $scope.Uncertain){_SetDiscoveryRuntimeUnconfirmed $Profile.Prefix $SharedState -Recovered};$result=@{Running=$true};return $result}
        $scope.Decision=if($scope.Uncertain){'unconfirmed'}else{'not_observed'}
        if($scope.Uncertain){_DiscoveryCount retained_uncertain;_SetDiscoveryRuntimeUnconfirmed $Profile.Prefix $SharedState}
        $result=@{Running=$false};return $result
    }catch{$scope.Outcome='failed';$scope.Uncertain=$true;throw}
    finally{_ExitServerDiscovery $lease $SharedState $result}
}

# -----------------------------------------------------------------------------
#  START
# -----------------------------------------------------------------------------
function Get-EccLaunchCopyHash([byte[]]$payload){
    $algorithm=[Security.Cryptography.SHA256]::Create()
    try{return [BitConverter]::ToString($algorithm.ComputeHash($payload)).Replace('-','')}finally{$algorithm.Dispose()}
}
function Remove-EccDesktopLaunchCopies($key,$state,[switch]$Detached) {
    if(!$state.DesktopLaunchCopies -or !$state.DesktopLaunchCopies[$key]){return}
    # The batch interpreter can still be reading its source after Java exits.
    if($state.FailedPriorityLaunches.Count){return}
    $binding=$state.PriorityLaunchJobs[$key+':Server']
    if($binding){
        if(!$Detached){return}
        try{if(@($binding.Owner.Snapshot()).Count){return}}catch{return}
    }
    $record=$state.DesktopLaunchCopies[$key]
    foreach($file in $record.Files){
        try{
            if([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($file.Path)) -ine (Get-EccLauncherWork)){throw 'Copy outside launcher work folder.'}
            if(![IO.File]::Exists($file.Path)){continue}
            $item=Get-Item -LiteralPath $file.Path -Force -ErrorAction Stop
            if($item.DirectoryName -ne $record.Directory -or $item.Name -notmatch '^\.ecc-launch-[0-9a-f]{32}\.(bat|ps1)$' -or
               $item.Attributes -band [IO.FileAttributes]::ReparsePoint -or $item.Length -ne $file.Length -or
               (Get-EccLaunchCopyHash ([IO.File]::ReadAllBytes($file.Path))) -ne $file.Hash){throw 'Copy changed.'}
            [IO.File]::Delete($file.Path)
        }catch{
            if($state.DesktopLauncherNotice){& $state.DesktopLauncherNotice $key ERROR 'A temporary launcher was changed or locked. ECC left that file untouched.'}
        }
    }
    $state.DesktopLaunchCopies.Remove($key)
}

function Get-EccLauncherWork {
    if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $script:ModuleRoot 'ConfigFiles.cs') -ErrorAction Stop}
    [Ecc.ConfigFiles]::GameWork((Split-Path -Parent $script:ModuleRoot),'Launchers')
}
function Get-EccSpecialLaunchPlan($profile){
    # Use the same checked command as Desktop preflight, including on Classic
    # and scheduled starts. Keep worker helpers out of the module scope.
    $ErrorActionPreference='Stop'
    $app=Split-Path -Parent $script:ModuleRoot
    if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $script:ModuleRoot 'ConfigFiles.cs')}
    . (Join-Path $app 'Desktop\LocalGuards.ps1')
    . (Join-Path $app 'Desktop\ManagedLauncher.ps1')
    $plan=Get-DesktopSpecialLauncherPlan -Profile (@{}+$profile) -PortableRoot $app
    if(!$plan -or !$plan.WorkingDirectory -or ![IO.Directory]::Exists($plan.WorkingDirectory)){
        Refuse 'Review the vendor launcher and working directory before starting.'
    }
    return $plan
}
function Write-EccLaunchCopies($key,$state,$files,$bytes){
    if(!$state.DesktopLaunchCopies){$state.DesktopLaunchCopies=@{}}
    if($state.DesktopLaunchCopies[$key]){throw 'A previous ECC launcher is still tracked. Verify its server has stopped.'}
    $folder=Get-EccLauncherWork
    if($folder -match '[%&|<>^!]'){throw 'The ECC folder contains unsupported batch characters.'}
    $record=@{Directory=$folder;Files=[Collections.Generic.List[object]]::new()}
    $state.DesktopLaunchCopies[$key]=$record
    foreach($name in $files.Keys){
        if($name -cnotmatch '^\.ecc-launch-[0-9a-f]{32}\.(bat|ps1)\z'){throw 'Invalid generated launcher name.'}
        $copy=[Ecc.ConfigFiles]::PathFor($folder,$name)
        $payload=$bytes.GetBytes($files[$name])
        $hash=Get-EccLaunchCopyHash $payload
        $stream=[IO.File]::Open($copy,'CreateNew','Write','None')
        try{$stream.Write($payload,0,$payload.Length)}catch{$stream.Dispose();[IO.File]::Delete($copy);throw}finally{$stream.Dispose()}
        $record.Files.Add(@{Path=$copy;Hash=$hash;Length=$payload.Length})
    }
    return $folder
}
function New-EccDesktopLaunchCopy($key,$path,$profile,$state,$workingDirectory,[switch]$RequireWrapper) {
    # Keep the original files intact. Only bypass a known terminal prompt, never
    # a wait on a child, a backup, an installation or a first-run confirmation.
    if(!$state.DesktopTrackLaunch -and !$RequireWrapper){return $path}
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try{
        if($state.DesktopLauncherNotice){& $state.DesktopLauncherNotice $key DEBUG 'Checking batch launcher for a final interactive key prompt.'}
        $source=Get-Item -LiteralPath $path -ErrorAction Stop
        if($source.Length -gt 524288 -or $source.Attributes -band [IO.FileAttributes]::ReparsePoint){return $path}
        # Round-trip byte for byte, including CRLF, original code page and BOM.
        $bytes=[Text.Encoding]::GetEncoding(28591)
        $bat=$bytes.GetString([IO.File]::ReadAllBytes($path))
        if($bat.Contains([char]0) -or $bat -match '(?i)%~(?:[a-z]*[fnxs][a-z]*)?0|%0\b'){return $path}
        $stem='.ecc-launch-'+[guid]::NewGuid().ToString('N')
        $folder=$source.DirectoryName
        # The temporary batch is outside the game. Capture the original
        # working directory at entry, before any command can change it.
        $captureFolder=$bat -match '%~dp0'
        if($captureFolder){
            if(!$workingDirectory){$workingDirectory=$profile.FolderPath}
            if(!$workingDirectory -or [IO.Path]::GetFullPath($workingDirectory).TrimEnd('\') -ne $folder.TrimEnd('\') -or
                $bat -match '^(?:\xEF\xBB\xBF)' -or $bat -match '(?i)%~(?!dp0)[a-z]*0'){return $path}
            $bat=$bat -replace '(?i)%~dp0','%ECC_ORIGINAL_LAUNCHER_DIR%'
            $bat='@set "ECC_ORIGINAL_LAUNCHER_DIR=%CD%\"'+"`r`n"+$bat
        }elseif($bat -match '(?i)%~[a-z]*0'){return $path}
        $files=[ordered]@{}
        $route='(?im)^([ \t]*@?set[ \t]+"?PSSCRIPTPATH=%SCRIPTDIR%)start\.ps1(?="?[ \t]*\r?$)'
        if($profile.KnownGame -eq 'Minecraft' -and [regex]::Matches($bat,$route).Count -eq 1){
            $scriptPath=Join-Path $folder 'start.ps1'
            $settingsPath=Join-Path $folder 'variables.txt'
            foreach($p in $scriptPath,$settingsPath){
                $f=Get-Item -LiteralPath $p -ErrorAction Stop
                if($f.Length -gt 524288 -or $f.Attributes -band [IO.FileAttributes]::ReparsePoint){return $path}
            }
            $vars=[IO.File]::ReadAllText($settingsPath)
            $ps=$bytes.GetString([IO.File]::ReadAllBytes($scriptPath))
            $assignment='(?im)^[ \t]*\$WaitForUserInput[ \t]*=[ \t]*\$ExternalVariables\[[''"]WAIT_FOR_USER_INPUT[''"]\][ \t]*;?[ \t]*(?=\r?$)'
            if($vars -match '(?m)^\s*WAIT_FOR_USER_INPUT=true\s*$' -and $vars -match '(?m)^\s*RESTART=false\s*$' -and
                [regex]::Matches($vars,'(?im)^\s*(RESTART|WAIT_FOR_USER_INPUT)\s*=').Count -eq 2 -and
                [regex]::Matches($ps,$assignment).Count -eq 1 -and $ps -match 'RawUI\.ReadKey' -and
                $ps -match '(?s)WaitForUserInput.{0,64}true.{0,64}PauseScript\s*\}\s*exit 0' -and
                $ps -notmatch 'SIG # Begin signature block|\$(?:\{)?(?:PSScriptRoot|PSCommandPath|MyInvocation)\b'){
                $files["$stem.ps1"]=[regex]::Replace($ps,$assignment,'$$WaitForUserInput = ''false''')
                $bat=[regex]::Replace($bat,$route,('$1'+$stem+'.ps1')).Replace('%SCRIPTDIR%'+$stem+'.ps1','%~dp0'+$stem+'.ps1')
            }
        }
        $finalPause='(?im)^[ \t]*@?pause(?:[ \t]*>[ \t]*nul)?[ \t]*(?=\s*\z)'
        if($bat -match $finalPause){$bat=$bat -replace $finalPause,'@rem ECC terminal pause skipped'}
        elseif(!$files.Count){return $path}
        if($RequireWrapper -and !$files.Count){throw 'The server pack launcher requires manual review.'}
        $files["$stem.bat"]=$bat
        if($state.DesktopLaunchCopies -and $state.DesktopLaunchCopies[$key]){return $path}
        $folder=Write-EccLaunchCopies $key $state $files $bytes
        if($state.DesktopLauncherNotice){& $state.DesktopLauncherNotice $key CONTEXT 'Using a temporary launcher without the final key prompt. Original launcher and backup steps preserved.'}
        return (Join-Path $folder "$stem.bat")
    }catch{
        Remove-EccDesktopLaunchCopies $key $state
        if($RequireWrapper){throw 'The Minecraft launcher cannot be reproduced safely. Review the server pack scripts before starting.'}
        if($state.DesktopLauncherNotice){& $state.DesktopLauncherNotice $key ERROR 'Could not prepare the unattended launcher. Using the original with process protection enabled.'}
        return $path
    }finally{
        if($state.DesktopLauncherNotice){& $state.DesktopLauncherNotice $key PERF ('Batch prompt check and launcher preparation took {0:N2} ms.' -f $clock.Elapsed.TotalMilliseconds)}
    }
}

function Remove-EccPzHeapLauncher {
    param([string]$Prefix,[hashtable]$SharedState)
    if(-not $SharedState.PzHeapLaunchers){return}
    $record=$SharedState.PzHeapLaunchers[$Prefix]
    if(-not $record){return}
    if($record.Pid){
        $process=$null
        try{
            try{$process=[Diagnostics.Process]::GetProcessById([int]$record.Pid)}catch [ArgumentException]{$process=$null}
            if($process -and -not $process.HasExited -and (-not $record.StartedUtc -or $process.StartTime.ToUniversalTime().Ticks -eq $record.StartedUtc)){return}
        }catch{return}finally{if($process){$process.Dispose()}}
    }
    try{
        $path=[IO.Path]::GetFullPath([string]$record.Path)
        if([IO.Path]::GetDirectoryName($path) -ine (Get-EccLauncherWork)){return}
        if(-not [string]::Equals([IO.Path]::GetDirectoryName($path).TrimEnd('\'),([string]$record.Root).TrimEnd('\'),[StringComparison]::OrdinalIgnoreCase) -or [IO.Path]::GetFileName($path) -notmatch '^\.ecc-pz-[a-f0-9]{32}\.bat$'){return}
        if([IO.File]::Exists($path)){
            if([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint){return}
            if((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $record.Hash){_Log ('['+$Prefix+'] PZ managed launcher changed externally; retained its file and recovery record.') -Level WARN;return}
            [IO.File]::Delete($path)
        }
        $SharedState.PzHeapLaunchers.Remove($Prefix)
    }catch{_Log ('['+$Prefix+'] PZ managed launcher cleanup could not finish; retained its recovery record.') -Level WARN}
}
function New-EccPzHeapLauncher {
    param([hashtable]$Profile,[hashtable]$SharedState)
    $prefix=([string]$Profile.Prefix).ToUpperInvariant()
    $plan=Get-EccProfileMemoryPlan $Profile
    if($plan.Mode -ne 'PzBatch'){throw 'Unsupported PZ server launcher.'}
    if($plan.Error){throw $plan.Error}
    # Disabled legacy profiles can have dormant numbers. Generate from the
    # vendor command in either case without changing the saved profile.
    if(!$plan.Enabled){
        $Profile=@{}+$Profile
        $Profile.MinRamGB=$Profile.MaxRamGB=$null
        $Profile.PzHeapOverrideEnabled=$true
    }
    Remove-EccPzHeapLauncher $prefix $SharedState
    if($SharedState.PzHeapLaunchers[$prefix]){throw 'A previous PZ managed launcher is still owned or changed. Resolve it before starting another override.'}
    $root=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
    if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $script:ModuleRoot 'ConfigFiles.cs') -ErrorAction Stop}
    $source=[Ecc.ConfigFiles]::PathFor($root,$Profile.Executable)
    $item=Get-Item -LiteralPath $source -ErrorAction Stop
    if($item.Length -gt 65536 -or $item.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Unsupported PZ launcher file.'}
    $vendor=[Ecc.ConfigFiles]::Read($source,$null)
    if($vendor.Text.Length -gt 65536 -or $vendor.Text -match '[^\x09\x0a\x0d\x20-\x7e]' -or
        $vendor.Hash -cne [Ecc.ConfigFiles]::Hash([Text.Encoding]::ASCII.GetBytes($vendor.Text))){throw 'PZ managed launcher currently requires an ASCII BAT file.'}
    $converted=ConvertTo-EccPzHeapLauncher $Profile $vendor.Text
    $work=Get-EccLauncherWork
    if($work -match '[%&|<>^!]'){throw 'The ECC folder contains unsupported batch characters.'}
    $path=Join-Path $work ('.ecc-pz-'+[guid]::NewGuid().ToString('N')+'.bat')
    # The approved PZ batch only uses %~dp0 to set its initial directory.
    # Launch directly in that directory, preserving all relative game paths.
    $output=[Text.Encoding]::ASCII.GetBytes(($converted.Text -replace '(?im)^[ \t]*@?cd /d "%~dp0"[ \t]*(?=\r?$)','@rem ECC started in the original launcher directory'))
    $stream=$null;$created=$false
    try{
        $stream=[IO.File]::Open($path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None);$created=$true
        $stream.Write($output,0,$output.Length);$stream.Dispose();$stream=$null
        $record=@{Root=$work;Path=$path;Hash=[Ecc.ConfigFiles]::Hash($output);VendorHash=$vendor.Hash;Pid=0;StartedUtc=0L}
        $SharedState.PzHeapLaunchers[$prefix]=$record
    }catch{if($stream){$stream.Dispose()};if($created -and [IO.File]::Exists($path)){[IO.File]::Delete($path)};throw}
    $initial=if($null -eq $converted.InitialBytes){'JVM default'}else{[string]$converted.InitialBytes+' bytes'}
    _Log ('['+$prefix+'] PZ ECC launcher: initial '+$initial+'; maximum '+$converted.MaximumBytes+' bytes. Original launcher unchanged.')
    return $path
}
function _GetEccJarLaunchArguments {
    param([hashtable]$Profile,[string]$LaunchArgs)
    $memory=Get-EccProfileMemoryPlan $Profile
    if($memory.Error){throw $memory.Error}
    $parts=[Collections.Generic.List[string]]::new()
    if($memory.JvmArguments){$parts.Add($memory.JvmArguments)}
    if($Profile.AOTCache -and $Profile.AOTCache.Trim()){$parts.Add('-XX:AOTCache="'+$Profile.AOTCache+'"')}
    $parts.Add('-jar "'+$Profile.Executable+'"')
    if($Profile.AssetFile -and $Profile.AssetFile.Trim()){$parts.Add('--assets "'+$Profile.AssetFile+'"')}
    if($LaunchArgs -and $LaunchArgs.Trim()){$parts.Add($LaunchArgs)}
    return ($parts -join ' ')
}
function New-EccRuntimeLogPath([string]$Prefix) {
    # The profile's ServerLogPath is a game log to read, never an ECC output target.
    if(!$script:ModuleRoot -or $Prefix -notmatch '^[a-z0-9_-]{1,32}\z'){throw 'Invalid ECC capture root or prefix.'}
    $dir=[IO.Path]::GetFullPath((Split-Path -Parent $script:ModuleRoot))
    foreach($segment in 'Logs','ServerControl'){
        $dir=[IO.Path]::Combine($dir,$segment)
        [Ecc.Diagnostics]::AssertPortableWrite((Split-Path -Parent $script:ModuleRoot),$dir)
        if(![IO.Directory]::Exists($dir)){[void][IO.Directory]::CreateDirectory($dir)}
        if([IO.File]::GetAttributes($dir) -band [IO.FileAttributes]::ReparsePoint){throw 'ECC log directories cannot be redirected.'}
    }
    return [IO.Path]::Combine($dir,$Prefix+'-'+[guid]::NewGuid().ToString('N')+'.log')
}
function _GetSatisfactoryLogLaunchArgs {
    param([hashtable]$Profile, [string]$LaunchArgs)

    if ($Profile.DisableFileTail -eq $true -or
        $LaunchArgs -match '(?i)(?:^|\s)-?(?:abslog|log)\s*=') { return $LaunchArgs }

    $strategy = if ($Profile.LogStrategy) { [string]$Profile.LogStrategy } else { 'SingleFile' }
    $logPath = ''
    if ($strategy -eq 'SingleFile') {
        $logPath = [Environment]::ExpandEnvironmentVariables([string]$Profile.ServerLogPath)
    } elseif ($strategy -eq 'NewestFile') {
        $root = [Environment]::ExpandEnvironmentVariables([string]$Profile.ServerLogRoot)
        if ([string]::IsNullOrWhiteSpace($root)) {
            $root = [Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
            if ($Profile.ServerLogSubDir) { $root = Join-Path $root ([string]$Profile.ServerLogSubDir) }
        }
        $name = [string]$Profile.ServerLogFile
        if ([string]::IsNullOrWhiteSpace($name) -or $name -eq '*.log') { $name = 'FactoryGame.log' }
        if ($name -match '[*?]' -or $name -eq '$LOGFILE') { return $LaunchArgs }
        if (-not [string]::IsNullOrWhiteSpace($root)) { $logPath = Join-Path $root $name }
    }
    if ([string]::IsNullOrWhiteSpace($logPath)) { return $LaunchArgs }
    if (-not [IO.Path]::IsPathRooted($logPath)) {
        $logPath = Join-Path ([string]$Profile.FolderPath) $logPath
    }
    $logPath = [IO.Path]::GetFullPath($logPath)
    # FactoryServer manages the native log directory.
    return ($LaunchArgs + ' -abslog="' + $logPath + '"')
}

function Assert-EccEditionPortsFree($Plan,$Local){
    if(!$Plan){return}
    # A local snapshot only. Do not bind, connect, or stop an existing owner.
    try{
        if(!$Local){$Local=[Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties()}
        $udp=if($Plan.udp.Count){$local.GetActiveUdpListeners()}
        $tcp=if($Plan.tcp.Count){$local.GetActiveTcpListeners()}
    }catch{throw [IO.InvalidDataException]::new('Could not inspect local ports. Check Windows networking and retry before starting.')}
    foreach($protocol in 'udp','tcp'){
        $listeners=if($protocol -eq 'udp'){$udp}else{$tcp}
        foreach($port in $Plan[$protocol]){
            if($port -in $listeners.Port){
                throw [IO.InvalidDataException]::new("Local $($protocol.ToUpperInvariant()) port $port is in use. Check the running server and its port settings.")
            }
        }
    }
}

function Start-GameServer {
    param([string]$Prefix, [switch]$IsAutoRestart, [switch]$FromEccButton, $OperationContext,
        [ValidateSet('online','restarted','scheduled_restart_done')][string]$LaunchNoticeEvent='online',
        [hashtable]$CommandReply)

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan8 = [Ecc.Diagnostics]::Begin('function:Start-GameServer', 'ServerManager.psm1:6945', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        $serverGate=$null;$nativeOwner=$null;$proc=$null
        try {
        $prefix  = $Prefix.ToUpper()
        if($script:State){$serverGate=_GetServerLifecycleGate $prefix;[Threading.Monitor]::Enter($serverGate)}
        if ($OperationContext) { $OperationContext.Report('Checking profile and server process') }
    $profile = _GetProfile $prefix
    if (-not $script:State) {
        _Log "[$($profile.GameName)] ServerManager state not initialized. Call Initialize-ServerManager first." -Level ERROR
        return $( $__eccDiagResult8 = $false; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $__eccDiagResult8); $__eccDiagResult8 )
    }

    if($script:State.AppClosing) { throw 'ECC is shutting down; new server launches are blocked.' }
    if($script:State.ProfileStoreBusy) { throw 'ECC is updating profiles. Retry the server launch when that operation finishes.' }
    Assert-EccNoFailedPriorityLaunch $script:State $prefix Server

    $status = Get-ServerStatus -Prefix $prefix
    if($status.RunningKnown -eq $false){throw 'Process discovery is unconfirmed; launch refused to avoid starting a duplicate server. Retry after discovery is available.'}
    if ($status.Running) {
        if ($LaunchNoticeEvent -in @('scheduled_restart_done','restarted')) {
            try { _Log "[$($profile.GameName)] Restart found a process already running (PID $($status.Pid))." -Level WARN }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            # A discovered process can belong to startup already in progress.
            # Retire an obsolete restart/stop display without promoting readiness.
            Clear-ServerRuntimeState -Prefix $prefix -SharedState $script:State -OnlyIfState restarting,waiting_restart,stopped
        } else {
            try { _Log "[$($profile.GameName)] Start found a process already running (PID $($status.Pid))." -Level WARN }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            # Discovery alone cannot advance a starting profile or erase a newer readiness failure.
            Clear-ServerRuntimeState -Prefix $prefix -SharedState $script:State -OnlyIfState restarting,waiting_restart,stopped
            if (-not $IsAutoRestart) {
                try { _ClearDiscordCommandContext -Prefix $prefix }
                catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            }
        }
        try { [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, 'already_running') }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        return 'already_running'
    }

    # The lifecycle gate above excludes a concurrent launch for this prefix.
    # Refuse before environment/file/process changes: a later legacy capture
    # attachment must never overwrite an owner retained by failed cleanup.
    _AssertNoRetainedOutputCapture $prefix
    # Pin Java only for this launch. A discovered runtime must never become
    # a saved override on a later Classic restart. Keep the Desktop helpers
    # (including Refuse and LocalPath) private to each validation call.
    $javaLaunch=$profile.Executable -in 'java','java.exe' -or $profile.Executable -match '\.jar$'
    if($javaLaunch){
        $profile=@{}+$profile
        $checkJava={
            param($candidate)
            $ErrorActionPreference='Stop'
            $guards=Join-Path (Split-Path -Parent $script:ModuleRoot) 'Desktop\LocalGuards.ps1'
            if(![IO.File]::Exists($guards)){
                throw [IO.InvalidDataException]::new('Java launch validation is missing. Restore the ECC Desktop files before starting.')
            }
            . $guards
            Assert-EccLaunchJava $candidate
            $work=Get-EccJavaWorkingDirectory $candidate
            if($work.issue -or !$work.path -or ![IO.Path]::IsPathRooted($candidate.DesktopJavaPath)){
                Refuse 'Check the selected Java runtime and working directory before starting.'
            }
            $candidate.WorkingDirectory=$work.path
        }
        $profile.FolderPath=[Environment]::ExpandEnvironmentVariables([string]$profile.FolderPath)
        & $checkJava $profile
    }
    # Classic automatic restarts also receive imported profiles. Check before
    # building the command or attaching the output recorder.
    Assert-EccDesktopServerFiles $profile.FolderPath $profile.Executable $profile.KnownGame {param($path) [IO.Path]::GetFullPath($path)}
    $editionPlan=Assert-EccEditionIdentity -Profile $profile -Launch -PassThru
    if($profile.StopMethod -eq 'manual' -and ($IsAutoRestart -or $LaunchNoticeEvent -ne 'online')){
        throw [IO.InvalidDataException]::new('Manual shutdown requires a fresh operator start. Verify the previous server has exited first.')
    }
    $exe    = $profile.Executable
    $folder = $profile.FolderPath
    $launchArgs = [string]$profile.LaunchArgs
    $special=$null
    if($exe -match '\.(cmd|ps1|vbs|js|wsf|url)\z'){
        throw [IO.InvalidDataException]::new('This script requires manual review. Select a supported vendor BAT or the dedicated server executable.')
    }
    if($exe -match '\.bat\z'){$memory=Get-EccProfileMemoryPlan $profile}
    if(($exe -match '\.bat\z' -and $memory.Mode -ne 'PzBatch') -or (_TestProfileGame $profile '7DaysToDie')){
        $special=Get-EccSpecialLaunchPlan $profile
        $launchArgs=[string]$special.LaunchArgs
    }

    if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
        _Log "[$($profile.GameName)] Folder not found: $folder" -Level ERROR
        Set-ServerRuntimeState -Prefix $prefix -State 'failed' -Detail 'Start failed: server folder not found.'
        _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_start' -Values @{ Reason = 'Server folder not found. Check the profile path.' })
        return $( $__eccDiagResult8 = $false; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $__eccDiagResult8); $__eccDiagResult8 )
    }

    $ramGuardResult = $null
    try {
        $ramGuardResult = Test-StartBlockedByRam -Profile $profile
    } catch {
        try { _Log "[$($profile.GameName)] RAM guard check failed: $($_.Exception.Message)" -Level WARN }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
    }
    if ($ramGuardResult.Blocked) {
        # The guard has refused this attempt. Reporting cannot reopen admission.
        $detail = if ($ramGuardResult.Reason) { $ramGuardResult.Reason } else { 'System RAM usage is above the configured safety limit.' }
        try { Set-ServerRuntimeState -Prefix $prefix -State 'blocked' -Detail $detail }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }

        $snapshotSummary = ''
        $gameName = $prefix
        $blockedSummary = "Start blocked by RAM guard | $detail"
        try {
            if ($ramGuardResult.Snapshot) {
                $snapshotSummary = "Used {0}% RAM, free {1} GB, total {2} GB." -f $ramGuardResult.Snapshot.UsedPercent, $ramGuardResult.Snapshot.FreeGb, $ramGuardResult.Snapshot.TotalGb
            }
            $blockedSummary = _JoinNotificationParts -Parts @('Start blocked by RAM guard', $detail, $snapshotSummary)
            $gameName = _GetNotificationGameName -Profile $profile -Prefix $prefix
        } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        try { _Log "[$gameName] $blockedSummary" -Level WARN }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        try { _GameLog -Prefix $prefix -Line ("[WARN] {0}" -f $blockedSummary) }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        try {
            _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'blocked' -Values @{
                Reason = (_FormatDiscordMessageTemplate -Template '{Reason} {SnapshotSummary}' -Tokens @{ Reason = $detail; SnapshotSummary = $snapshotSummary })
            })
        } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        try { [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $false) }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        return $false
    }

    Set-ServerRuntimeState -Prefix $prefix -State 'starting' -Detail 'Launching server process...'
    # The entire argument string can contain private values, including positional ones.
    # Never publish it or the expanded process command line to log subscribers.
    _Log "[$($profile.GameName)] Starting -> $exe"
    _Log "[$($profile.GameName)] Start debug: folder='$folder' exe='$exe' arguments supplied=$(![string]::IsNullOrWhiteSpace($launchArgs))" -Level DEBUG
    # The successful process launch below owns the STARTING notice. Announcing
    # here as well creates two STARTING messages for one ECC button press.

    try {
        # Only set SteamAppId for Valheim (tolerate renamed profiles)
        if (_TestProfileGame -Profile $profile -KnownGame 'Valheim') {
            [System.Environment]::SetEnvironmentVariable("SteamAppId", "892970", "Process")
            [System.Environment]::SetEnvironmentVariable("SteamGameId", "892970", "Process")
        } else {
            # Clear for other games first, then inject per-profile SteamAppId if present
            [System.Environment]::SetEnvironmentVariable("SteamAppId", $null, "Process")
            [System.Environment]::SetEnvironmentVariable("SteamGameId", $null, "Process")
        }

        # --- PER-PROFILE STEAMAPPID INJECTION (e.g. 7 Days to Die = 251570) ---
        $appId=if($special.SteamAppId){[string]$special.SteamAppId}else{([string]$profile.SteamAppId).Trim()}
        if ($appId -and $appId -ne '0') {
            [System.Environment]::SetEnvironmentVariable("SteamAppId", $appId, "Process")
            [System.Environment]::SetEnvironmentVariable("SteamGameId", $appId, "Process")
            _Log "[$($profile.GameName)] SteamAppId=$appId injected into process environment"
        }

        # Write Satisfactory output to the same file ECC's reader selects.
        if (_TestProfileGame -Profile $profile -KnownGame 'Satisfactory') {
            $launchArgs = _GetSatisfactoryLogLaunchArgs -Profile $profile -LaunchArgs $launchArgs
            _Log "[$($profile.GameName)] Prepared launch arguments for Satisfactory log capture." -Level DEBUG
        }

        # --- $LOGFILE TOKEN EXPANSION (7 Days to Die timestamped log) ---
        # The profile stores -logfile "$LOGFILE" in LaunchArgs; expand it to a real path now.
        $expandedLogFile = ''
        if ($launchArgs -match '\$LOGFILE') {
            $expandedLogFile = New-EccRuntimeLogPath $prefix
            $launchArgs      = $launchArgs -replace '\$LOGFILE', $expandedLogFile.Replace('$','$$')
            _Log "[$($profile.GameName)] Expanded LOGFILE -> $expandedLogFile"
        }
        $pzBatch=$false
        $psi = [System.Diagnostics.ProcessStartInfo]::new()
        $workingDirectorySetting = [string](_GetProfileValue -Profile $profile -Name 'WorkingDirectory' -Default $folder)
        if($special){$workingDirectorySetting=$special.WorkingDirectory}
        if ([string]::IsNullOrWhiteSpace($workingDirectorySetting)) {
            $workingDirectory = $folder
        } elseif ([System.IO.Path]::IsPathRooted($workingDirectorySetting)) {
            $workingDirectory = $workingDirectorySetting
        } else {
            $workingDirectory = Join-Path $folder $workingDirectorySetting
        }
        if (-not (Test-Path -LiteralPath $workingDirectory -PathType Container)) {
            if($special){throw [IO.InvalidDataException]::new('The verified launcher directory disappeared. Review the installation before starting.')}
            if($javaLaunch){throw [IO.InvalidDataException]::new('The Java working directory disappeared. Check the installation before starting.')}
            if($editionPlan){throw [IO.InvalidDataException]::new('The verified working directory disappeared. Check the installation before starting.')}
            _Log "[$($profile.GameName)] Working directory not found: $workingDirectory. Falling back to profile folder '$folder'." -Level WARN
            $workingDirectory = $folder
        }
        $psi.WorkingDirectory       = $workingDirectory
        $isShortcut = $exe -match '\.lnk$'
        $psi.UseShellExecute        = $isShortcut
        $psi.RedirectStandardInput  = -not $isShortcut
        $defaultHideConsoleWindow = $false
        if (_TestProfileGame -Profile $profile -KnownGame '7DaysToDie') {
            $defaultHideConsoleWindow = $true
        }
        $hideConsoleWindow = [bool](_GetProfileValue -Profile $profile -Name 'HideConsoleWindow' -Default $defaultHideConsoleWindow)
        $psi.CreateNoWindow         = $hideConsoleWindow

        # Optional stdout/stderr capture to a log file (for servers that don't write logs)
        $captureOut = $false
        $logPath = ''
        if ($null -ne $profile.CaptureOutput) {
            $captureOut = [bool]$profile.CaptureOutput
        }
        $captureMode = ''
        if ($null -ne $profile.CaptureOutputMode) {
            $captureMode = "$($profile.CaptureOutputMode)".Trim()
        }
        if ($captureOut -and !$isShortcut -and $profile.ServerLogPath) {
            $logPath = New-EccRuntimeLogPath $prefix
            if ($captureMode -ine 'ShellRedirect' -or $special) {
                $psi.RedirectStandardOutput = $true
                $psi.RedirectStandardError  = $true
            }
        }

        # A verified equivalent can replace a vendor BAT with its exact EXE
        # command. For SPT shortcuts the tracked branch resolves the target.
        if ($special.DirectFile) {
            $psi.FileName=$special.DirectFile
            $psi.Arguments=$launchArgs
        }elseif ($isShortcut) {
            $fullShortcut = Join-Path $folder $exe
            if (-not (Test-Path -LiteralPath $fullShortcut -PathType Leaf)) {
                _Log "[$($profile.GameName)] Shortcut not found: $fullShortcut" -Level ERROR
                Set-ServerRuntimeState -Prefix $prefix -State 'failed' -Detail 'Start failed: shortcut not found.'
                _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_start' -Values @{ Reason = 'Server shortcut not found. Check the profile executable.' })
                return $( $__eccDiagResult8 = $false; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $__eccDiagResult8); $__eccDiagResult8 )
            }
            $psi.FileName = $fullShortcut
            $psi.Arguments = $launchArgs
            $psi.RedirectStandardOutput = $false
            $psi.RedirectStandardError = $false
        }

        # --- BAT FILES ---
        elseif ($exe -match '\.bat$') {
            $psi.FileName  = 'cmd.exe'
            $batPath = Join-Path $folder $exe
            $pzBatch=$memory.Mode -eq 'PzBatch'
            if(!$pzBatch -and (_TestProfileGame $profile ProjectZomboid) -and
                ($profile.PzHeapOverrideEnabled -or [IO.Path]::GetFileName($exe) -match '^(?:StartServer64(?:_nosteam)?|ProjectZomboidServer)\.bat\z')){
                throw 'Select a supported PZ server BAT inside its vendor folder before setting the heap.'
            }
            if($pzBatch){
                if($memory.Error){throw $memory.Error}
                if($profile.EccDesktop.launch -eq 'Manual' -and $memory.Enabled){throw 'Manual PZ launch cannot apply a heap override.'}
                $managed=$profile.EccDesktop.launch -eq 'Managed copy'
                if(!$managed -and $profile.DesktopManagedBatch){throw 'Stale PZ managed launcher selection. Review the saved launcher.'}
                # A generated PZ batch always runs the bundled JVM and resolves
                # the classpath relative to the vendor directory. StartSuspended
                # consumes the local variable as well as the process settings.
                $workingDirectory=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$folder))
                $psi.WorkingDirectory=$workingDirectory
                if($managed){
                    $checkManaged={
                        param($candidate)
                        $ErrorActionPreference='Stop'
                        $app=Split-Path -Parent $script:ModuleRoot
                        . (Join-Path $app 'Desktop\LocalGuards.ps1')
                        . (Join-Path $app 'Desktop\ManagedLauncher.ps1')
                        $check=Invoke-DesktopLauncher -Profile $candidate -Operation Inspect -PortableRoot $app
                        if($check.state -ne 'Ready' -or !$check.managedFile -or
                            ($candidate.DesktopManagedBatch -and $candidate.DesktopManagedBatch -cne $check.managedFile)){
                            throw 'PZ managed launcher or settings changed. Review and reapply the managed copy or restore the original.'
                        }
                        [Ecc.ConfigFiles]::PathFor((Get-EccLauncherWork),$check.managedFile)
                    }
                    $batPath=& $checkManaged $profile
                    $expectedHash=$profile.EccDesktop.managedLauncher.copyHash
                }else{
                    $batPath=New-EccPzHeapLauncher $profile $script:State
                    $expectedHash=$script:State.PzHeapLaunchers[$prefix].Hash
                }
                $pzSource=$batPath
                if($script:State.DesktopTrackLaunch){$batPath=New-EccDesktopLaunchCopy $prefix $batPath $profile $script:State $psi.WorkingDirectory}
            }else{
                $psi.FileName=Join-Path $env:SystemRoot 'System32\cmd.exe'
                if($special.MinecraftWrapper){
                    $batPath=New-EccDesktopLaunchCopy $prefix $special.File $profile $script:State $workingDirectory -RequireWrapper
                    if($batPath -ieq $special.File){throw 'The Minecraft server pack launcher requires manual review.'}
                }elseif($special.ManagedFile){
                    if($special.ManagedFile -cnotmatch '^\.ecc-managed-[0-9a-f]{32}\.bat\z'){throw 'Invalid managed launcher receipt.'}
                    $batPath=[Ecc.ConfigFiles]::PathFor((Get-EccLauncherWork),$special.ManagedFile)
                }elseif($special.Text -and $special.Text -notmatch '[^\x09\x0a\x0d\x20-\x7e]'){
                    $leaf='.ecc-launch-'+[guid]::NewGuid().ToString('N')+'.bat'
                    $work=Write-EccLaunchCopies $prefix $script:State @{$leaf=$special.Text} ([Text.Encoding]::ASCII)
                    $batPath=[Ecc.ConfigFiles]::PathFor($work,$leaf)
                }else{throw 'This vendor BAT requires manual review. Select a supported launcher before starting.'}
            }
            $argTail = if ([string]::IsNullOrWhiteSpace($launchArgs)) { '' } else { " $launchArgs" }
            $psi.Arguments = '/d /s /c ""'+$batPath+'"'+$argTail+'"'
        }

        # --- JAR FILES (Java servers including Hytale) ---
        elseif ($exe -match '\.jar$') {
            $javaArgs = _GetEccJarLaunchArguments -Profile $profile -LaunchArgs $launchArgs

            $psi.FileName  = $profile.DesktopJavaPath
            $psi.Arguments = $javaArgs
        }

        # --- JAVA EXECUTABLE ---
        elseif ($exe -ieq 'java' -or $exe -ieq 'java.exe') {
            $psi.FileName  = $profile.DesktopJavaPath
            $memory = Get-EccProfileMemoryPlan $profile
            if($memory.Error){throw $memory.Error}
            $psi.Arguments = (($memory.JvmArguments+' '+$launchArgs).Trim())
        }

        # --- NORMAL EXE ---
        else {
            $fullExe = if($editionPlan){[IO.Path]::GetFullPath([IO.Path]::Combine($folder,$exe))}else{Join-Path $folder $exe}
            if (-not (Test-Path -LiteralPath $fullExe -PathType Leaf)) {
                _Log "[$($profile.GameName)] Executable not found: $fullExe" -Level ERROR
                Set-ServerRuntimeState -Prefix $prefix -State 'failed' -Detail 'Start failed: executable not found.'
                _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_start' -Values @{ Reason = 'Server executable not found. Check the profile executable.' })
                return $( $__eccDiagResult8 = $false; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $__eccDiagResult8); $__eccDiagResult8 )
            }

            if($editionPlan){
                Assert-EccEditionPortsFree $editionPlan
                _Log "[$prefix] Checked edition $($editionPlan.edition) launch settings, working directory and local listener conflicts." -Level DEBUG
            }
            if ($captureOut -and $logPath -and $captureMode -ieq 'ShellRedirect') {
                if($logPath -match '[%!]'){throw 'Shell capture requires an ECC folder without command expansion characters.'}
                [IO.File]::Open($logPath,'CreateNew','Write','None').Dispose()
                $escapedExe = $fullExe.Replace('"','""')
                $cmdLine = "`"$escapedExe`""
                if ($launchArgs -and $launchArgs.Trim() -ne '') {
                    $cmdLine += " $launchArgs"
                }
                $cmdLine += " >> `"$logPath`" 2>&1"
                $psi.FileName  = 'cmd.exe'
                $psi.Arguments = '/d /s /c "'+$cmdLine+'"'
                _Log "[$($profile.GameName)] Using shell redirection capture -> $logPath"
                _Log "[$($profile.GameName)] ShellRedirect debug: file='cmd.exe' with output redirection." -Level DEBUG
            } else {
                $psi.FileName  = $fullExe
                $psi.Arguments = $launchArgs
            }
        }

        # --- START PROCESS ---
        if ($OperationContext) { $OperationContext.Report('Launching server process') }
        $requested=[string]$profile.ProcessPriority
        $trackWrapper=$script:State['DesktopTrackLaunch'] -eq $true -or $isShortcut -or $special -or $exe -match '(?i)(\.bat$|\.jar$|^(?:java|java\.exe)$)'
        if($trackWrapper -or ($isShortcut -and [Ecc.PriorityLaunchJob]::HasPortableTemp) -or $requested -in @('Idle','BelowNormal','Normal','AboveNormal','High','RealTime')) {
            $nativeExe=$psi.FileName;$nativeArgs=$psi.Arguments;$nativeDir=$workingDirectory;$windowStyle=1
            if($isShortcut){
                $shell=$null;$shortcut=$null
                try {
                    $shell=New-Object -ComObject WScript.Shell
                    $shortcut=$shell.CreateShortcut($psi.FileName)
                    $nativeExe=[Environment]::ExpandEnvironmentVariables([string]$shortcut.TargetPath)
                    $nativeArgs=(([string]$shortcut.Arguments)+' '+$launchArgs).Trim()
                    $shortcutDir=[Environment]::ExpandEnvironmentVariables([string]$shortcut.WorkingDirectory)
                    if($shortcutDir){$nativeDir=$shortcutDir}
                    $windowStyle=[int]$shortcut.WindowStyle
                } finally {
                    if($shortcut){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shortcut)}
                    if($shell){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell)}
                }
                if($nativeExe -notmatch '\.(exe|com)\z' -or [IO.Path]::GetFileNameWithoutExtension($nativeExe) -in 'cmd','powershell','pwsh','wscript','cscript','mshta'){
                    throw 'This shortcut needs manual review. Select the vendor BAT or dedicated server executable directly.'
                }
            }
            if(-not [IO.Path]::IsPathRooted($nativeExe)){
                $command=Get-Command $nativeExe -CommandType Application -ErrorAction Stop | Select-Object -First 1
                $nativeExe=$command.Source
            }
            # Desktop worker streams carry control messages. Give uncaptured games
            # NUL handles so their output cannot fill or hold open the worker pipes.
            # Explicit capture and server stdin have independent handles.
            $preserveConsole=$script:State['DesktopTrackLaunch'] -ne $true
            if($special){
                $review=Get-EccSpecialLaunchPlan $profile
                foreach($field in 'File','WorkingDirectory','LaunchArgs','EffectiveArguments','Hash','Text','ManagedFile','CopyHash','DirectFile',
                    'ConfigHash','ConfigPath','Port','Capacity','SteamAppId','JavaArchive','MinecraftWrapper','start.ps1','variables.txt'){
                    if($special[$field] -cne $review[$field]){throw 'The launcher, settings or active config changed. Review and verify again before starting.'}
                }
                if(!$special.DirectFile){
                    if($special.ManagedFile){
                        if(([Ecc.ConfigFiles]::Read($batPath,$null)).Hash -cne $special.CopyHash){throw 'Managed launcher changed before start.'}
                    }else{
                        $copies=$script:State.DesktopLaunchCopies[$prefix].Files
                        $required=if($special.MinecraftWrapper){2}else{1}
                        if($copies.Count -ne $required -or $copies[-1].Path -cne $batPath){throw 'ECC launcher ownership changed before start.'}
                        foreach($item in $copies){
                            if(([Ecc.ConfigFiles]::Read($item.Path,$null)).Hash -cne $item.Hash){throw 'ECC launcher changed before start.'}
                        }
                    }
                }
            }
            if($pzBatch){
                # Recheck after the final progress callback, including a
                # possible unattended copy with its terminal pause removed.
                if($managed){
                    if((& $checkManaged $profile) -cne $pzSource){throw 'PZ managed launcher changed before start.'}
                }else{
                    $record=$script:State.PzHeapLaunchers[$prefix]
                    $vendorPath=[Ecc.ConfigFiles]::PathFor($workingDirectory,$exe)
                    if(([Ecc.ConfigFiles]::Read($vendorPath,$null)).Hash -cne $record.VendorHash){throw 'PZ vendor launcher changed before start.'}
                    $effective=@{}+$profile
                    if(!$memory.Enabled){$effective.MinRamGB=$effective.MaxRamGB=$null;$effective.PzHeapOverrideEnabled=$true}
                    $verified=Get-EccProfileMemoryPlan $effective
                    if($verified.Error){throw $verified.Error}
                }
                if(([Ecc.ConfigFiles]::Read($pzSource,$null)).Hash -cne $expectedHash){throw 'PZ ECC launcher changed before start.'}
                if($batPath -cne $pzSource){
                    $copy=$script:State.DesktopLaunchCopies[$prefix].Files
                    if($copy.Count -ne 1 -or $copy[0].Path -cne $batPath -or
                        ([Ecc.ConfigFiles]::Read($batPath,$null)).Hash -cne $copy[0].Hash){throw 'PZ unattended launcher changed before start.'}
                }
            }
            if($javaLaunch){
                # Recheck the pinned runtime, JAR and assets after the last
                # progress callback. Never substitute another runtime here.
                & $checkJava $profile
                if($profile.DesktopJavaPath -ine $nativeExe -or $profile.WorkingDirectory -ine $nativeDir){
                    throw [IO.InvalidDataException]::new('Java launch paths changed. Run Verify again before starting.')
                }
            }
            $nativeOwner=[Ecc.PriorityLaunchJob]::StartSuspended($nativeExe,$nativeArgs,$nativeDir,$psi.RedirectStandardInput,$hideConsoleWindow,$psi.RedirectStandardOutput,$psi.StandardOutputEncoding,$null,$psi.StandardErrorEncoding,$preserveConsole,$windowStyle)
            $proc=$nativeOwner.RootProcess
        } else {
            [Ecc.PriorityLaunchJob]::PrepareGameEnvironment($psi)
            $proc = [System.Diagnostics.Process]::Start($psi)
        }
        if (-not $proc) {
            _Log "[$($profile.GameName)] Failed to start process (null proc returned)" -Level ERROR
            Set-ServerRuntimeState -Prefix $prefix -State 'failed' -Detail 'Start failed: process did not launch.'
            _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_start' -Values @{ Reason = 'The server process did not launch.' })
            return $( $__eccDiagResult8 = $false; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $__eccDiagResult8); $__eccDiagResult8 )
        }
        # Register immediately so a later output/setup failure cannot orphan a launched server.
        if($script:State.PzHeapLaunchers[$prefix]){$script:State.PzHeapLaunchers[$prefix].Pid=$proc.Id}
        $script:State.RunningServers[$prefix]=@{Pid=$proc.Id;StartTime=$proc.StartTime;Process=$proc;ServerLogPath=''}
        if($editionPlan){
            $script:State.RunningServers[$prefix].DesktopEdition=@{id=$editionPlan.edition;port=$editionPlan.gamePort}
        }
        if($script:State.PzHeapLaunchers[$prefix]){
            $script:State.PzHeapLaunchers[$prefix].Pid=$proc.Id
            $script:State.PzHeapLaunchers[$prefix].StartedUtc=$proc.StartTime.ToUniversalTime().Ticks
        }
        [void](Set-EccLaunchedProcessPriority -Process $proc -Profile $profile -SharedState $script:State -TrackDefaultLaunch:$trackWrapper -LaunchedImage $nativeExe)
        if($nativeOwner){
            Register-EccPriorityLaunchJob -SharedState $script:State -Prefix $prefix -Source Server -Owner $nativeOwner
            $script:State.RunningServers[$prefix].DesktopNativeImage=$nativeExe
            if($special.JavaArchive){$script:State.RunningServers[$prefix].JavaArchive=$special.JavaArchive}
            $script:State.PriorityLaunchJobs[$prefix+':Server'].RuntimeEntry=$script:State.RunningServers[$prefix]
            if($psi.RedirectStandardOutput){_StartNativeCapturedOutput -Prefix $prefix -Owner $nativeOwner -Path $logPath}
            if($nativeOwner.StandardInput){$script:State.StdinHandles[$prefix]=$nativeOwner.StandardInput}
            $nativeOwner.Resume()
        }
        try { _Log "[$($profile.GameName)] Start debug: actual file='$($psi.FileName)' workingDir='$workingDirectory' pid=$($proc.Id)" -Level DEBUG }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }

        if (-not $nativeOwner -and $captureOut -and $logPath -and $captureMode -ine 'ShellRedirect') {
            try {
                # Managed reader delegates have no PowerShell runspace dependency.
                # Publish the cleanup owner before it opens/attaches any resource.
                _StartManagedCapturedOutput -Prefix $prefix -Process $proc -Path $logPath
                try { _Log "[$($profile.GameName)] Capturing stdout/stderr -> $logPath" }
                catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            } catch {
                # Setup's safe first-fault notice is already claimed by the
                # observer. A missing owner (e.g. constructor refusal) needs a
                # bounded fallback; logging failure must not lose process tracking.
                try{if(-not $script:State.LogWriters[$prefix].CaptureHealth){_Log 'ECC could not initialize managed output capture; server process tracking is retained and output coverage is unconfirmed.' -Level WARN}}catch{}
            }
        }

        # --- LOG PATH RESOLUTION ---
        # Prefer the runtime-expanded path (e.g. 7DTD timestamped log) over
        # the static profile value which may be empty or contain unexpanded tokens.
        $srvLogPath = ''
        if ($expandedLogFile -ne '') {
            $srvLogPath = $expandedLogFile
        } elseif ($logPath) {
            $srvLogPath = $logPath
        } elseif ($null -ne $profile.ServerLogPath -and "$($profile.ServerLogPath)".Trim() -ne '') {
            $srvLogPath = "$($profile.ServerLogPath)".Trim()
        }

        $script:State.RunningServers[$prefix].ServerLogPath=$srvLogPath
        _ResetPlayerActivityTracking -Prefix $prefix -SharedState $script:State
        _ClearPendingAutoRestart -Prefix $prefix
        _ClearPendingScheduledRestart -Prefix $prefix

        if (-not $nativeOwner -and -not $isShortcut -and $proc.StandardInput) {
            $script:State.StdinHandles[$prefix] = $proc.StandardInput
        }

        $script:State.ShutdownFlags[$prefix] = $false
        if ($script:State.StopRequestedAt.ContainsKey($prefix)) {
            $script:State.StopRequestedAt.Remove($prefix)
        }

        if (_ProfileUsesDeferredReadySignal -Profile $profile) {
            $readyDetail = if ($IsAutoRestart) {
                'Process restarted. Waiting for server readiness signal.'
            } else {
                'Process started. Waiting for server readiness signal.'
            }
            Set-ServerRuntimeState -Prefix $prefix -State 'starting' -Detail $readyDetail
        } else {
            $onlineDetail = if ($IsAutoRestart) {
                'Server process restarted successfully.'
            } else {
                'Server process started successfully.'
            }
            Set-ServerRuntimeState -Prefix $prefix -State 'online' -Detail $onlineDetail
        }

        # Discord's acknowledgement suppresses preparatory lifecycle messages.
        # Release it before the sole successful process-launch notice, even when
        # restart completes before the command-context timeout.
        if (-not $IsAutoRestart) {
            try { _ClearDiscordCommandContext -Prefix $prefix }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        }
        # --- LOG SUCCESS ---
        if ($IsAutoRestart) {
            try { _Log "[$($profile.GameName)] Automatic restart launched the server process (PID $($proc.Id))." }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            try { _GameLog -Prefix $prefix -Line "[INFO] Automatic restart launched the server process (PID $($proc.Id))." }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            try { _SendDiscordLifecycleWebhook -Profile $profile -Prefix $prefix -Event 'restarted_auto' -Values @{Pid=$proc.Id} -Tag 'ONLINE' | Out-Null }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        } elseif ($LaunchNoticeEvent -eq 'scheduled_restart_done') {
            _WriteScheduledRestartNotice $script:State $profile $prefix "Scheduled restart launched the server process (PID $($proc.Id)). Player readiness requires separate confirmation." -ProgramLog -GameLog
            try { _SendDiscordLifecycleWebhook -Profile $profile -Prefix $prefix -Event $LaunchNoticeEvent -Values @{ Pid=$proc.Id } -Tag 'ONLINE' | Out-Null }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        } elseif ($LaunchNoticeEvent -eq 'restarted') {
            # The process is registered. A later notice failure must not turn
            # that launch into a failed restart or cause another launch.
            try { _Log "[$($profile.GameName)] Restart launched the server process (PID $($proc.Id))." }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            try { _GameLog -Prefix $prefix -Line "[INFO] Restart launched the server process (PID $($proc.Id))." }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            try {
                $sent=_SendDiscordLifecycleWebhook -Profile $profile -Prefix $prefix -Event $LaunchNoticeEvent -Values @{Pid=$proc.Id} -Tag 'ONLINE'
                if ($null -ne $CommandReply -and $sent -is [bool] -and -not $sent) { $CommandReply.LaunchNoticeSkipped=$true }
            }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        } else {
            try { _Log "[$($profile.GameName)] Started (PID $($proc.Id))" }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            try { _GameLog -Prefix $prefix -Line "[INFO] Started (PID $($proc.Id))" }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            $notice='unconfirmed'
            try {
                $sent=_SendDiscordLifecycleWebhook -Profile $profile -Prefix $prefix -Event $LaunchNoticeEvent -Values @{Pid=$proc.Id;FromEccButton=[bool]$FromEccButton} -Tag 'ONLINE'
                if ($sent -is [bool]) { $notice=if ($sent) {'queued'} else {'skipped'} }
            } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            if ($null -ne $CommandReply) { $CommandReply.LaunchNoticeOutcome=$notice }
        }

        try { [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $true) }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        return $true
    }
    catch {
        $startFailure=$_
        $nativeFailure=Get-EccPriorityLaunchFailure $startFailure
        $startReason=if($nativeFailure.OriginalFailure){$nativeFailure.OriginalFailure.Message}else{$startFailure.Exception.Message}
        try{
            try{[void](_CompleteFailedPriorityLaunch $script:State $prefix Server $nativeOwner $proc $startFailure)}
            catch{_Log 'Suspended server cleanup or publication is unconfirmed; any retained owner must be released before another launch.' -Level ERROR}
            _LogProfileError -Prefix $prefix -Profile $profile -Action 'start' -Function 'Start-GameServer' -Message ("Server launch or later setup failed: {0}" -f $startReason) -ErrorRecord $startFailure -Fallback 'Any tracked process and unconfirmed native ownership remain distinct from this setup failure.' -Recovery 'review retained ownership before retry; offline state and gameplay readiness are not established by this error'
            Set-ServerRuntimeState -Prefix $prefix -State 'failed' -Detail ("Launch/setup failed: {0}" -f $startReason)
            _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_start' -Values @{ Reason = $startReason })
            _ClearDiscordCommandContext -Prefix $prefix
        }catch{throw $startFailure} # Original cause and retained ownership survive a reporting failure.
        try { [Ecc.Diagnostics]::ResultObject($__eccDiagSpan8, $false) }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        return $false
    }

        } catch {
            try { [Ecc.Diagnostics]::Error($__eccDiagSpan8, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId) }
            catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            throw
        } finally {
            try {
                if ($script:State) { Remove-EccPzHeapLauncher -Prefix $prefix -SharedState $script:State }
                if ($script:State) { Remove-EccDesktopLaunchCopies $prefix $script:State }
            } finally {
                if ($serverGate) { [Threading.Monitor]::Exit($serverGate) }
                try { [Ecc.Diagnostics]::End($__eccDiagSpan8) }
                catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            }
        }
    }

# -----------------------------------------------------------------------------
#  SAFE SHUTDOWN  (global - applies to ALL games)
#  1. Save  2. Wait SaveWaitSeconds  3. Stop
# -----------------------------------------------------------------------------
function _AssertExpectedPzInstance {
    param([string]$Prefix,$Binding)
    if(-not $Binding -or $Binding.Prefix -ine $Prefix -or -not $Binding.Entry){throw 'Expected PZ instance binding is incomplete.'}
    $entry=$script:State.RunningServers[$Prefix]
    if(_TestForeignServerPid $script:State $Prefix $Binding.ProcessId){throw 'Expected PZ process has another owner.'}
    if(($Binding.Profile -and ![object]::ReferenceEquals($script:State.Profiles[$Prefix],$Binding.Profile)) -or
        -not [object]::ReferenceEquals($entry,$Binding.Entry) -or [int]$entry.Pid -ne [int]$Binding.ProcessId -or
        -not [object]::ReferenceEquals($script:State.StdinHandles[$Prefix],$Binding.Stdin)){
        throw 'Expected PZ runtime entry or stdin changed; delayed action refused.'
    }
    $process=$null
    try {
        $process=[Diagnostics.Process]::GetProcessById([int]$Binding.ProcessId)
        [void]$process.Handle
        if($process.HasExited -or $process.StartTime.ToUniversalTime().Ticks -ne [long]$Binding.StartedUtc){throw 'Expected PZ process exited or was replaced.'}
    } finally {if($process){$process.Dispose()}}
}

function _SendExpectedPzCommand {
    param([string]$Prefix,$Binding,[string]$Command)
    if(Test-EccBackupCommand $Command){throw 'ECC does not request server backups.'}
    _AssertExpectedPzInstance $Prefix $Binding
    if(-not ('Ecc.PzCommandWrite' -as [type])){throw 'Owned PZ command transport is not initialized.'}
    $write=[Ecc.PzCommandWrite]::new($Binding.Stdin,$Command)
    $clock=[Diagnostics.Stopwatch]::StartNew();$expired=$false
    try {while(-not $write.Join(100)){if($clock.ElapsedMilliseconds -ge 5000){$expired=$true}}}
    finally {$write.WaitForRelease()}
    if($expired -or $write.ErrorType){throw 'Expected-instance PZ command failed or timed out; native write has been joined.'}
    return $true
}

function Invoke-PzExpectedLifecycle {
    param([string]$Prefix,[hashtable]$ExpectedBinding,[ValidateSet('Stop','Restart')][string]$Action,$OperationContext,[switch]$ForEccExit)
    $key=$Prefix.ToUpperInvariant();$pin=$null;$completed=$false;$intentOwned=$false
    $priorRuntime=if($script:State.ServerRuntimeState){$script:State.ServerRuntimeState[$key]}else{$null}
    try {
        $profile=_GetProfile $key
        if(-not (_TestProfileGame -Profile $profile -KnownGame ProjectZomboid)){throw 'Expected-instance lifecycle is only supported for PZ.'}
        if($profile.StopMethod -notin @('stdin','processKill')){throw 'Expected-instance PZ stop requires stdin or captured process-tree stop.'}
        if([int]$profile.SaveWaitSeconds -lt 0 -or [int]$profile.SaveWaitSeconds -gt 600){throw 'Expected-instance PZ save wait is outside the supported range.'}
        _AssertExpectedPzInstance $key $ExpectedBinding
        if($script:State.ShutdownFlags[$key]){throw 'PZ already has an active shutdown intent; delayed action refused.'}
        # Retain a native process handle across save/wait/stop, preventing PID reuse
        # from turning later prefix lookups into signals to an unrelated process.
        $pin=[Diagnostics.Process]::GetProcessById([int]$ExpectedBinding.ProcessId);[void]$pin.Handle
        if($pin.StartTime.ToUniversalTime().Ticks -ne [long]$ExpectedBinding.StartedUtc){throw 'PZ instance changed before lifecycle pin.'}
        if($OperationContext){$OperationContext.ThrowIfCancellationRequested()}
        if($ForEccExit -and $Action -ne 'Stop'){throw 'ECC exit cannot authorize a PZ restart.'}
        if($script:State.AppClosing -and -not $ForEccExit){throw 'ECC is closing; delayed PZ lifecycle admission refused.'}
        $intentOwned=$true
        $result=if($Action -eq 'Restart'){
            Restart-GameServer -Prefix $key -OperationContext $OperationContext -ExpectedPzBinding $ExpectedBinding
        }else{
            Invoke-SafeShutdown -Prefix $key -SkipInGameAnnouncements -OperationContext $OperationContext -ExpectedPzBinding $ExpectedBinding
        }
        if($result -isnot [bool] -or -not $result){throw 'Expected-instance PZ lifecycle did not confirm completion.'}
        $completed=$true
        return @{Success=$true;Message=$(if($Action -eq 'Restart'){'PZ stopped and replacement process launched; await JOINABLE.'}else{'PZ safe shutdown completed.'})}
    } finally {
        # Before the actual stop, cancellation/failure must not leave a live server
        # permanently marked as intentionally shutting down. Failed post-stop
        # cleanup retains its existing shutdown intent and resources for retry.
        if($intentOwned -and -not $completed -and $pin -and -not $pin.HasExited -and [object]::ReferenceEquals($script:State.RunningServers[$key],$ExpectedBinding.Entry)){
            $script:State.ShutdownFlags[$key]=$false
            if($script:State.StopRequestedAt){$script:State.StopRequestedAt.Remove($key)|Out-Null}
            if($script:State.ServerRuntimeState){
                if($priorRuntime){$script:State.ServerRuntimeState[$key]=$priorRuntime}
                else{$script:State.ServerRuntimeState.Remove($key)|Out-Null}
            }
        }
        if($pin){$pin.Dispose()}
    }
}

function _TestAutomaticServerOwner($State,$Prefix,$Profile,$Entry){
    if(!$Entry.Pid -or !$Entry.StartTime -or $State.AppClosing -or $State.StopMonitor -or
       ![object]::ReferenceEquals($State.Profiles[$Prefix],$Profile) -or
       ![object]::ReferenceEquals($State.RunningServers[$Prefix],$Entry)){return $false}
    $live=$null
    try{
        $live=Get-Process -Id $Entry.Pid -ErrorAction Stop
        return (_TestTrackedServerProcess $State $Prefix $Entry $live)
    }catch{return $false}
    finally{if($live -and ![object]::ReferenceEquals($live,$Entry.Process)){$live.Dispose()}}
}

function _AssertAutomaticServerTarget($State,$Prefix,$Profile,$Entry,[bool]$Scheduled,[bool]$AllowOccupied){
    if(!$Entry){return}
    $activity=$State.PlayerActivityState[$Prefix]
    if($Scheduled){
        if($Profile.ScheduledRestartEnabled -eq $false -or $State.Settings.ScheduledRestartEnabled -eq $false -or
           ($AllowOccupied -and $Profile.ScheduledRestartEnabled -ne $true -and $State.Settings.ScheduledRestartEnabled -ne $true)){
            throw 'Scheduled restart settings changed. Automatic shutdown cancelled.'
        }
    }else{$AllowOccupied=$false}
    if(!(_TestCurrentPlayerEvidence $State $Prefix $activity -AllowOccupied:$AllowOccupied) -or
       !(_TestAutomaticServerOwner $State $Prefix $Profile $Entry)){
        throw 'The player roster or server owner changed. Automatic shutdown cancelled.'
    }
}

function Invoke-SafeShutdown {
    param([string]$Prefix, [switch]$Quiet, [switch]$SkipInGameAnnouncements, $OperationContext,$ExpectedPzBinding,[string]$ExpectedFailedLaunchOwnerId='', [hashtable]$CommandReply,[switch]$Maintenance,
        $ExpectedAutomaticEntry,[switch]$ScheduledRestart,[switch]$AllowOccupied)

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan9 = [Ecc.Diagnostics]::Begin('function:Invoke-SafeShutdown', 'ServerManager.psm1:7323', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        try {
        $prefix  = $Prefix.ToUpper()
    $maintenanceOptions=@{}
    if($Maintenance){
        if(!$script:State.DesktopTrackLaunch -or !$script:State.DesktopMaintenanceCheck -or
           !$script:State.PriorityLaunchJobs[$prefix+':Server'] -or !$script:State.RunningServers[$prefix] -or
           $ExpectedFailedLaunchOwnerId -or ($script:State.FailedPriorityLaunches -and $script:State.FailedPriorityLaunches[$prefix+':Server'])){
            throw [IO.InvalidDataException]::new('Maintenance requires a managed running desktop server.')
        }
        $maintenanceOptions.Maintenance=$true
    }
    if($ExpectedFailedLaunchOwnerId -or ($script:State.FailedPriorityLaunches -and $script:State.FailedPriorityLaunches[$prefix+':Server'])){
        if($ExpectedPzBinding){throw 'A player-confirmed PZ request cannot authorize a different failed launch owner; use its explicit retained-owner stop.'}
        $cleanup = _StopFailedPriorityServer $prefix $ExpectedFailedLaunchOwnerId
        if ($null -ne $CommandReply) { $CommandReply.StopPhase='failed_launch_cleanup' }
        return $cleanup
    }
    $profile = _GetProfile $prefix
    if($ExpectedPzBinding){_AssertExpectedPzInstance $prefix $ExpectedPzBinding;$profile=$profile.Clone()}
    $automaticStopSent=$false
    $automaticPreparing=$false
    if($ExpectedAutomaticEntry){
        _AssertAutomaticServerTarget $script:State $prefix $profile $ExpectedAutomaticEntry $ScheduledRestart $AllowOccupied
        if($ExpectedAutomaticEntry.ContainsKey('StopProcessIdentities')){throw 'A previous server stop is still unresolved.'}
        $automaticPreparing=$true
    }

    # Preserve the stop intent through process teardown so the monitor cannot
    # mistake an ECC-requested stop for a crash during a cleanup race.
    if (-not $script:State.ContainsKey('StopRequestedAt')) {
        $script:State['StopRequestedAt'] = [hashtable]::Synchronized(@{})
    }

    if (-not $script:State.RunningServers.ContainsKey($prefix)) {
        try {
            [void](Sync-RunningServersFromProcesses -SharedState $script:State)
        } catch {
            _LogThrottled -Key "SyncRunningServers::SafeShutdown::${prefix}" -Msg "[$($profile.GameName)] Failed to sync running servers before shutdown: $($_.Exception.Message)" -Level WARN -WindowSeconds 30
        }
    }

    $status = if($ExpectedPzBinding){@{Running=$true;Pid=$ExpectedPzBinding.ProcessId}}else{Get-ServerStatus -Prefix $prefix}
    if($ExpectedAutomaticEntry -and (!$status.Running -or $status.Pid -ne $ExpectedAutomaticEntry.Pid -or
       ![object]::ReferenceEquals($script:State.RunningServers[$prefix],$ExpectedAutomaticEntry))){throw 'Automatic shutdown target changed.'}
    if($status.RunningKnown -eq $false){throw 'Process discovery is unconfirmed; shutdown cannot be reported complete. Existing tracking was retained.'}
    if (-not $status.Running) {
        if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited before shutdown. Check the game and save files.')}
        _Log "[$($profile.GameName)] Safe shutdown requested but server is not running." -Level WARN
        _ClearServerSessionCaches -Prefix $prefix -SharedState $script:State
        Set-ServerRuntimeState -Prefix $prefix -State 'stopped' -Detail 'Server is already offline.'
        if ($null -ne $CommandReply) { $CommandReply.StopPhase='already_stopped' }
        return $( $__eccDiagResult9 = $true; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan9, $__eccDiagResult9); $__eccDiagResult9 )
    }

    $stopEntry=$script:State.RunningServers[$prefix]
    # Refuse before announcing, saving or scheduling an escalation.
    if(($profile.StopMethod -eq 'stdin' -and (Test-EccBackupCommand $profile.StdinStopCommand)) -or
       ($profile.StopMethod -eq 'http' -and (Test-EccBackupEndpoint ([uri]$profile.StopHttpUrl).PathAndQuery))){
        throw [IO.InvalidDataException]::new('ECC does not request server backups. Check the stop command.')
    }
    if($profile.StopMethod -eq 'stdin' -and (_TestProfileGame $profile Satisfactory) -and
       (Test-EccSatisfactorySaveCommand $profile.StdinStopCommand)){
        throw [IO.InvalidDataException]::new('Satisfactory stop commands cannot select save slots. Use the Shutdown API.')
    }
    if($profile.StopMethod -eq 'manual'){
        throw [IO.InvalidDataException]::new('Manual shutdown required. Save and exit through the game, then verify it is offline. No automatic stop was attempted.')
    }
    if($profile.KnownGame -in 'Ark','Rust','Terraria' -or $profile.EditionId -eq 'bed' -or $profile.Executable -match '(^|[\\/])bedrock_server\.exe$'){
        if(!$script:State.PriorityLaunchJobs -or !$script:State.PriorityLaunchJobs[$prefix+':Server'].Owner -or
            $profile.StopMethod -ne 'stdin' -or [string]::IsNullOrWhiteSpace($profile.StdinStopCommand)){
            throw [IO.InvalidDataException]::new('An owned console and graceful stop command are required. No save or shutdown command was sent.')
        }
    }
    $ownedHytale=$script:State.DesktopTrackLaunch -and $profile.KnownGame -eq 'Hytale'
    if($ownedHytale -and (!$script:State.PriorityLaunchJobs -or !$script:State.PriorityLaunchJobs[$prefix+':Server'].Owner)){
        throw [IO.InvalidDataException]::new('Hytale console ownership was lost. No stop command was sent.')
    }
    if($ownedHytale -and ($profile.StopMethod -ne 'stdin' -or $profile.StdinStopCommand -ne 'stop')){
        throw [IO.InvalidDataException]::new('Hytale requires an owned console stop command. No shutdown command was sent.')
    }
    if($script:State.DesktopTrackLaunch){
        if(!(Test-EccDesktopShutdownTarget $prefix $profile $stopEntry)){
            if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited before shutdown.')}
            return $true
        }
        $stopEntry.DesktopStopIdentity=($stopEntry.DesktopRoleView.Games|ForEach-Object {"$($_.Pid):$($_.StartedUtc)"}|Sort-Object) -join ','
    }
    $isolatedGame=_GetIsolatedGame $profile
    $stopPid=$stopEntry.Pid
    if($isolatedGame -and (!$stopEntry -or $stopEntry.Pid -ne $status.Pid -or (_TestForeignServerPid $script:State $prefix $stopEntry.Pid))){
        throw 'Server ownership changed before shutdown. No save or stop was sent.'
    }
    if($stopEntry -and -not $stopEntry.ContainsKey('StopProcessIdentities')) {
        $nativeBinding=if($script:State.PriorityLaunchJobs){$script:State.PriorityLaunchJobs[$prefix+':Server']}else{$null}
        if($nativeBinding){$stopEntry.StopProcessIdentities=@(_GetNativeStopIdentities $nativeBinding.Owner)}
        else {
        $live=Get-Process -Id ([int]$stopEntry.Pid) -ErrorAction SilentlyContinue
        try {
        if($live -and $stopEntry.Process -and $live.StartTime.ToUniversalTime().Ticks -ne $stopEntry.Process.StartTime.ToUniversalTime().Ticks) {
            throw "Tracked PID $($stopEntry.Pid) was reused; refusing to stop an unrelated process."
        }
        $stopEntry.StopProcessIdentities=@(_GetProcessTreeIdentities -RootPid ([int]$stopEntry.Pid) -ExpectedStartedUtc $(if($ExpectedPzBinding){[long]$ExpectedPzBinding.StartedUtc}elseif($stopEntry.StartTime){([datetime]$stopEntry.StartTime).ToUniversalTime().Ticks}else{0}))
        } finally {if($live){$live.Dispose()}}
        }
    }
    if($isolatedGame){
        foreach($member in $stopEntry.StopProcessIdentities){
            if(_TestForeignServerPid $script:State $prefix $member.Pid){throw 'Stop tree overlaps another server. Shutdown refused.'}
        }
    }
    $script:State.ShutdownFlags[$prefix] = $true
    if ($OperationContext) { $OperationContext.Report('Preparing safe shutdown and player announcements') }
    Set-ServerRuntimeState -Prefix $prefix -State 'stopping' -Detail 'Preparing safe shutdown...'

    if (-not $SkipInGameAnnouncements) {
        try {
            [void](_InvokeInGameAnnouncementCountdown -Prefix $prefix -Profile $profile -Kind 'shutdown' -SharedState $script:State)
        } catch {
            _Log "[$($profile.GameName)] Shutdown countdown announcement failed: $($_.Exception.Message)" -Level WARN
        }
    }

    # Step 1: Determine wait time
    $wait = 15
    if ($null -ne $profile.SaveWaitSeconds -and "$($profile.SaveWaitSeconds)".Trim() -ne '') {
        $wait = [int]$profile.SaveWaitSeconds
    }

    # Step 2: Save
    if(!(Test-EccDesktopShutdownTarget $prefix $profile $stopEntry)){
        if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited before saving.')}
        return $true
    }
    # Legacy Satisfactory profiles requested a named slot before Shutdown.
    # Leave saving to the game's native lifecycle instead of rotating that slot.
    $saveMethod = if($profile.KnownGame -eq 'Hytale' -or $profile.SaveMethod -eq 'SatisfactoryApi' -or (_TestProfileGame $profile Satisfactory)){'none'}else{_CoalesceStr $profile.SaveMethod 'none'}
    if ($saveMethod -ne 'none') {
        _Log "[$($profile.GameName)] Attempting save command (method: $saveMethod)..."
        try { _GameLog -Prefix $prefix -Line "[INFO] Attempting save command (method: $saveMethod)" } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        if ($OperationContext) { $OperationContext.Report('Sending the server save request') }
        if($ExpectedAutomaticEntry){_AssertAutomaticServerTarget $script:State $prefix $profile $ExpectedAutomaticEntry $ScheduledRestart $AllowOccupied}
        $saveResult = _ExecuteSave -Prefix $prefix -Profile $profile -ExpectedPzBinding $ExpectedPzBinding @maintenanceOptions
        if($Maintenance -and !$saveResult){throw [IO.InvalidDataException]::new('The maintenance save request failed. No stop command was sent. Check the game console.')}
        if($ExpectedPzBinding -and -not $saveResult){throw 'PZ save transport did not succeed; expected-instance stop refused.'}
        if ($saveResult) {
            _Log "[$($profile.GameName)] Save command sent successfully. Waiting ${wait}s..."
            try { _GameLog -Prefix $prefix -Line "[INFO] Save command sent. Waiting ${wait}s before shutdown" } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            Set-ServerRuntimeState -Prefix $prefix -State 'stopping' -Detail ("Save sent. Waiting {0}s before shutdown." -f $wait)
            if (-not $Quiet -and -not (_ShouldSuppressDiscordLifecycleWebhook -Prefix $prefix -Tag 'SAVING')) {
                _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'saving' -Values @{ WaitSeconds = $wait })
            }
        } else {
            _Log "[$($profile.GameName)] Save command failed or not configured - still waiting ${wait}s." -Level WARN
            try { _GameLog -Prefix $prefix -Line "[WARN] Save command failed or not configured. Waiting ${wait}s before shutdown" } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
            Set-ServerRuntimeState -Prefix $prefix -State 'stopping' -Detail ("Save unavailable. Waiting {0}s before shutdown." -f $wait)
            if (-not $Quiet -and -not (_ShouldSuppressDiscordLifecycleWebhook -Prefix $prefix -Tag 'WAITING')) {
                _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'waiting_no_save' -Values @{ WaitSeconds = $wait })
            }
        }
    } else {
        _Log "[$($profile.GameName)] No save method configured - waiting ${wait}s for graceful shutdown..."
        try { _GameLog -Prefix $prefix -Line "[INFO] No save method configured. Waiting ${wait}s before shutdown" } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
        Set-ServerRuntimeState -Prefix $prefix -State 'stopping' -Detail ("Waiting {0}s before shutdown." -f $wait)
        if (-not $Quiet -and -not (_ShouldSuppressDiscordLifecycleWebhook -Prefix $prefix -Tag 'WAITING')) {
            _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'waiting' -Values @{ WaitSeconds = $wait })
        }
    }

    # Step 3: Wait. Report measured elapsed time for this known-duration stage.
    if ($script:State.DesktopShutdownPump -and !$OperationContext -and !$ExpectedPzBinding) {
        $waitClock=[Diagnostics.Stopwatch]::StartNew()
        while($waitClock.Elapsed.TotalSeconds -lt $wait){
            & $script:State.DesktopShutdownPump $prefix 'saving' $wait $waitClock.Elapsed.TotalSeconds ''
        }
    } elseif ($OperationContext -or $ExpectedPzBinding) {
        $waitClock = [Diagnostics.Stopwatch]::StartNew()
        $waitMs = [Math]::Max(0, [double]$wait * 1000)
        while ($waitClock.Elapsed.TotalMilliseconds -lt $waitMs) {
            if($ExpectedPzBinding){_AssertExpectedPzInstance $prefix $ExpectedPzBinding;if($OperationContext){$OperationContext.ThrowIfCancellationRequested()}}
            if($OperationContext){$OperationContext.Report('Waiting for saves before stopping the server', [long]$waitClock.Elapsed.TotalMilliseconds, [long]$waitMs)}
            Start-Sleep -Milliseconds ([int][Math]::Max(1, [Math]::Min(250, $waitMs - $waitClock.Elapsed.TotalMilliseconds)))
        }
    } else { Start-Sleep -Seconds $wait }

    # Step 3: Stop
    if(!(Test-EccDesktopShutdownTarget $prefix $profile $stopEntry)){
        if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited during the save wait.')}
        return $true
    }
    if ($OperationContext) { $OperationContext.Report('Stopping the server process') }
    if($isolatedGame -and ($stopPid -ne $stopEntry.Pid -or ![object]::ReferenceEquals($stopEntry,$script:State.RunningServers[$prefix]))){throw 'Server changed during save. Stop refused.'}
    if($ExpectedAutomaticEntry){
        _AssertAutomaticServerTarget $script:State $prefix $profile $ExpectedAutomaticEntry $ScheduledRestart $AllowOccupied
        $automaticStopSent=$true
    }
    if($stopEntry -and $stopEntry.Pid -and $stopEntry.StartTime -and [object]::ReferenceEquals($script:State.RunningServers[$prefix],$stopEntry)){
        $at=Get-Date
        $stopEntry.StopIntent=@{At=$at;Pid=$stopEntry.Pid;Started=$stopEntry.StartTime;Owner=[WeakReference[object]]::new($stopEntry)}
        $script:State.StopRequestedAt[$prefix]=$at
    }
    _ExecuteStop -Prefix $prefix -Profile $profile -ExpectedPzBinding $ExpectedPzBinding @maintenanceOptions
    if($script:State.DesktopTrackLaunch -and $stopEntry.DesktopRoleView.Pending -and $script:State.PriorityLaunchJobs[$prefix+':Server']){
        _Log "[$prefix] Game exited. Launcher retained separately. No additional stop will be sent."
        return $true
    }

    if ($null -ne $CommandReply) { $CommandReply.StopPhase='stopped' }
    elseif (-not $Quiet) { _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'stopped') }
    _Log "[$($profile.GameName)] Safe shutdown complete."
    try { _GameLog -Prefix $prefix -Line "[INFO] Safe shutdown complete" } catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
    Set-ServerRuntimeState -Prefix $prefix -State 'stopped' -Detail 'Server stopped safely.'
    _ClearDiscordCommandContext -Prefix $prefix
    return $( $__eccDiagResult9 = $true; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan9, $__eccDiagResult9); $__eccDiagResult9 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan9, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($ExpectedAutomaticEntry -and $automaticPreparing -and !$automaticStopSent -and
               [object]::ReferenceEquals($ExpectedAutomaticEntry,$script:State.RunningServers[$prefix])){
                $ExpectedAutomaticEntry.Remove('StopProcessIdentities')
                $ExpectedAutomaticEntry.Remove('DesktopStopIdentity')
                $script:State.ShutdownFlags[$prefix]=$false
            }
            [Ecc.Diagnostics]::End($__eccDiagSpan9)
        }
    }

# -----------------------------------------------------------------------------
#  STOP (calls safe shutdown)
# -----------------------------------------------------------------------------
function Stop-GameServer {
    param([string]$Prefix,[switch]$Maintenance)
    if($Maintenance){return Invoke-SafeShutdown -Prefix $Prefix -Maintenance -Quiet -SkipInGameAnnouncements}
    return Invoke-SafeShutdown -Prefix $Prefix
}

# -----------------------------------------------------------------------------
#  RESTART
# -----------------------------------------------------------------------------
function Restart-GameServer {
    param([string]$Prefix, $OperationContext,$ExpectedPzBinding,[hashtable]$CommandReply)

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan10 = [Ecc.Diagnostics]::Begin('function:Restart-GameServer', 'ServerManager.psm1:7451', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        try {
        if($script:State.ProfileStoreBusy) { throw 'ECC is updating profiles. Retry the restart when that operation finishes.' }
        $prefix  = $Prefix.ToUpper()
    $profile = _GetProfile $prefix

    if($profile.StopMethod -eq 'manual'){throw [IO.InvalidDataException]::new('Restart unavailable with manual shutdown. Save and exit through the game first.')}
    if($profile.EditionId -or $profile.KnownGame -in 'Ark','Rust','Terraria' -or $profile.Executable -match '(^|[\\/])bedrock_server\.exe$'){
        Assert-EccEditionIdentity -Profile $profile -Launch
    }
    $isolateRestart=$ExpectedPzBinding -or (_GetIsolatedGame $profile)
    if($isolateRestart){
        $expectedRestartProfile=ConvertTo-Json -InputObject $profile -Depth 20 -Compress
        $restartEntry=$script:State.RunningServers[$prefix]
        $restartPid=$restartEntry.Pid
        if($restartEntry -and (_TestForeignServerPid $script:State $prefix $restartPid)){throw 'Restart refused because another server claims this process.'}
    }
    _Log "[$($profile.GameName)] Restart initiated."
    if ($OperationContext) { $OperationContext.Report('Preparing restart and player announcements') }
    Set-ServerRuntimeState -Prefix $prefix -State 'restarting' -Detail 'Restart sequence initiated.'
    if (-not (_ShouldSuppressDiscordLifecycleWebhook -Prefix $prefix -Tag 'RESTARTING')) {
        _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'restarting')
    }

    try {
        if(-not $ExpectedPzBinding){[void](_InvokeInGameAnnouncementCountdown -Prefix $prefix -Profile $profile -Kind 'restart' -SharedState $script:State)}
    } catch {
        _Log "[$($profile.GameName)] Restart countdown announcement failed: $($_.Exception.Message)" -Level WARN
    }

    if($isolateRestart -and ($restartPid -ne $script:State.RunningServers[$prefix].Pid -or
       ![object]::ReferenceEquals($restartEntry,$script:State.RunningServers[$prefix]) -or
       ![string]::Equals($expectedRestartProfile,(ConvertTo-Json -InputObject (_GetProfile $prefix) -Depth 20 -Compress),[StringComparison]::Ordinal))){
        throw 'Restart target changed during countdown. Shutdown refused.'
    }
    Invoke-SafeShutdown -Prefix $prefix -Quiet -SkipInGameAnnouncements -OperationContext $OperationContext -ExpectedPzBinding $ExpectedPzBinding | Out-Null
    Start-Sleep -Seconds 2

    if($ExpectedPzBinding -and ($script:State.AppClosing -or ($OperationContext -and $OperationContext.IsCancellationRequested))){throw 'PZ stopped; replacement launch cancelled because ECC is closing or cancellation was requested.'}
    if($isolateRestart -and -not [string]::Equals($expectedRestartProfile,(ConvertTo-Json -InputObject (_GetProfile $prefix) -Depth 20 -Compress),[StringComparison]::Ordinal)){
        throw 'Server stopped. Profile configuration changed during shutdown, so replacement launch was refused.'
    }
    $started = Start-GameServer -Prefix $prefix -OperationContext $OperationContext -LaunchNoticeEvent 'restarted' -CommandReply $CommandReply
    if($ExpectedPzBinding -and $started -is [string] -and $started -eq 'already_running'){throw 'Another process already occupies the profile; this delayed request did not launch it.'}
    # Start-GameServer owns the successful launch notice. A Discord profile
    # command publishes its own final failure reply when this call returns.
    if (-not $started -and -not $CommandReply.CallerPublishes) {
        try { _Webhook (New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'error_restart' -Values @{ Reason = 'The replacement launch was unconfirmed. Check the current process and Program Log before retrying.' }) }
        catch { Set-EccDiagnosticPublication $script:State ServerManager Failed }
    }
    _ClearDiscordCommandContext -Prefix $prefix
    return $( $__eccDiagResult10 = $started; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan10, $__eccDiagResult10); $__eccDiagResult10 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan10, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan10) }
    }

# -----------------------------------------------------------------------------
#  SEND STDIN COMMAND
# -----------------------------------------------------------------------------
function Send-ServerStdin {
    param([string]$Prefix, [string]$Command, [switch]$ReturnDetail,[switch]$OwnedOnly,[hashtable]$ExpectedEntry)

    $prefix  = $Prefix.ToUpper()
    $profile = _GetProfile $prefix

    $detail = @{
        Success     = $false
        Method      = 'None'
        Error       = ''
        ProcessName = ''
        TargetPid   = 0
        # Success preserves the existing adapter-call contract, not game delivery.
        Evidence    = $null
        SuccessMeaning = 'adapter_calls_returned'
        GameAcknowledgement = 'unobserved'
    }

    $nativeOutcome=New-EccNativeOutcome stdin
    try {
    if(Test-EccBackupCommand $Command){
        $nativeOutcome.Outcome='refused'
        $detail.Error='ECC does not request server backups.'
        return $(if($ReturnDetail){$detail}else{$false})
    }
    $selectedEntry=$script:State.RunningServers[$prefix]
    if(($ExpectedEntry -and ![object]::ReferenceEquals($ExpectedEntry,$selectedEntry)) -or
       [string]::IsNullOrWhiteSpace($Command) -or $Command -match '[\p{Cc}\u2028\u2029]'){
        $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused'
        $detail.Error='Invalid server input or changed target. No command sent.'
        return $(if($ReturnDetail){$detail}else{$false})
    }
    # ── Strategy 1: direct stdin handle (works for java/.exe launched directly) ──
    # Palworld's server console is often a separate cmd wrapper and does NOT read redirected stdin.
    $preferWindow = $false
    $stdinPreferWindow = _GetProfileValue -Profile $profile -Name 'StdinPreferWindow' -Default $false
    if ($stdinPreferWindow) {
        $preferWindow = $true
    }
    if (_TestProfileGame -Profile $profile -KnownGame 'Palworld') { $preferWindow = $true }

    if (-not $preferWindow -and $script:State.StdinHandles.ContainsKey($prefix)) {
        $handle = $script:State.StdinHandles[$prefix]
        $locked=$false
        try {
            $locked=[Threading.Monitor]::TryEnter($handle,250)
            $nativeOutcome.Phase='stream_write';$nativeOutcome.Selection='owned_stream';$nativeOutcome.Identity='published_stream'
            if(-not $locked){$nativeOutcome.Outcome='refused';$nativeOutcome.Stream='busy';$detail.Error='Owned server stdin is busy; retry after its current command finishes.';return $(if($ReturnDetail){$detail}else{$false})}
            if($locked){
                $current=$script:State.RunningServers[$prefix]
                $job=if($script:State.PriorityLaunchJobs){$script:State.PriorityLaunchJobs[$prefix+':Server']}
                $published=if($job){$job.Owner.StandardInput}else{$current.Process.StandardInput}
                $sharedWriter=$false
                foreach($key in @($script:State.StdinHandles.Keys)){
                    if($key -ne $prefix -and [object]::ReferenceEquals($handle,$script:State.StdinHandles[$key])){$sharedWriter=$true;break}
                }
                if($sharedWriter -or !$current -or ![object]::ReferenceEquals($selectedEntry,$current) -or
                   ![object]::ReferenceEquals($published,$handle) -or
                   ![object]::ReferenceEquals($script:State.StdinHandles[$prefix],$handle) -or
                   !(_TestTrackedServerProcess $script:State $prefix $current $current.Process)){
                    $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused'
                    $detail.Error='Server input ownership is unconfirmed. No command sent.'
                    return $(if($ReturnDetail){$detail}else{$false})
                }
            }
            $nativeOutcome.Stream='attempted'
            $handle.WriteLine($Command)
            $nativeOutcome.Phase='stream_flush'
            $handle.Flush()
            $nativeOutcome.Stream='returned';$nativeOutcome.Outcome='returned';$nativeOutcome.Phase='complete'
            $detail.Success     = $true
            $detail.Method      = 'Handle'
            $detail.ProcessName = $profile.ProcessName
            return $(if ($ReturnDetail) { $detail } else { $true })
        }
        catch {
            $nativeOutcome.Stream='threw';$nativeOutcome.FailurePhase=$nativeOutcome.Phase;$nativeOutcome.Fallback='stream_failed'
            if(Test-EccPzLifecyclePending $script:State $prefix){$nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused';$detail.Error='Owned PZ stdin failed during a pending lifecycle action; window fallback refused.';return $(if($ReturnDetail){$detail}else{$false})}
            $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused'
            $detail.Error='Stream delivery unconfirmed. Command was not replayed.'
            return $(if($ReturnDetail){$detail}else{$false})
        } finally {if($locked){[Threading.Monitor]::Exit($handle)}}
    }

    if($OwnedOnly){$nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused';$detail.Error='Owned server input unavailable. No window fallback.';return $(if($ReturnDetail){$detail}else{$false})}
    if(Test-EccPzLifecyclePending $script:State $prefix){$nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused';$detail.Error='PZ has an owned lifecycle action; unbound window fallback refused.';return $(if($ReturnDetail){$detail}else{$false})}

    # ── Strategy 2: find the game process window by ProcessName and send keys ──
    # Used when the server was launched via cmd.exe /c bat (stdin goes to cmd, not the game)
    $procName = _CoalesceStr $profile.ProcessName ''
    $windowProcName = _CoalesceStr (_GetProfileValue -Profile $profile -Name 'StdinWindowProcessName' -Default '') ''
    if ($windowProcName) { $procName = $windowProcName }
    if (-not $procName) {
        $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='no_process_name'
        $detail.Error       = "No ProcessName configured for window stdin fallback."
        $detail.ProcessName = ''
        return $(if ($ReturnDetail) { $detail } else { $false })
    }

    try {
        $nativeOutcome.Phase='selection';$nativeOutcome.Identity='unverified'
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue

        # A title or executable name alone never identifies a profile.
        $tracked=$selectedEntry
        if($tracked.Process.ProcessName){$procName=$tracked.Process.ProcessName}
        $windowCandidates=@(Get-Process -Name $procName -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
        $nativeOutcome.Candidates=[long]$windowCandidates.Count
        $owned=@($windowCandidates | Where-Object {
            $tracked.Process -and (_TestTrackedServerProcess $script:State $prefix $tracked $_)
        })
        if($owned.Count -ne 1){
            $nativeOutcome.Outcome='refused'
            $nativeOutcome.Selection=if($windowCandidates.Count){'expected_instance_refused'}else{'no_window'}
            $detail.Error='Cannot verify one tracked server window. No keys sent.'
            return $(if($ReturnDetail){$detail}else{$false})
        }
        $target=$owned[0]
        $nativeOutcome.Identity='creation_checked';$nativeOutcome.Selection='captured_identity'

        # SetForegroundWindow + SendKeys requires the window handle
        if(-not ('WinAPI' -as [type])){
            Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public class WinAPI {
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
'@
        }

        $hwnd = $target.MainWindowHandle
        if ($hwnd -eq [IntPtr]::Zero) {
            $nativeOutcome.Selection='window_lost';$nativeOutcome.Outcome='refused'
            $detail.Error       = "Process '$procName' has no main window handle."
            $detail.ProcessName = $procName
            $detail.TargetPid   = $target.Id
            return $(if ($ReturnDetail) { $detail } else { $false })
        }

        $nativeOutcome.Phase='restore';$nativeOutcome.Visibility='attempted'
        # ShowWindow reports previous visibility, never generic success/failure.
        $wasVisible=[WinAPI]::ShowWindow($hwnd, 9) # SW_RESTORE
        $nativeOutcome.Visibility=if($wasVisible){'previously_visible'}else{'previously_hidden'}
        $nativeOutcome.Phase='focus';$nativeOutcome.Focus='attempted'
        $focusReturned=[WinAPI]::SetForegroundWindow($hwnd)
        $nativeOutcome.Focus=if($focusReturned){'returned_true'}else{'returned_false'}
        $nativeOutcome.Phase='focus_wait'
        Start-Sleep -Milliseconds 200

        if(!$focusReturned -or !(_TestTrackedServerProcess $script:State $prefix $tracked $target) -or [WinAPI]::GetForegroundWindow() -ne $hwnd -or
            ![object]::ReferenceEquals($tracked,$script:State.RunningServers[$prefix])){
            $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused'
            $detail.Error='Tracked Server window focus is unconfirmed. No keys sent.'
            return $(if($ReturnDetail){$detail}else{$false})
        }
        $nativeOutcome.Phase='payload';$nativeOutcome.Payload='attempted'
        [System.Windows.Forms.SendKeys]::SendWait(($Command -replace '([+^%~(){}\[\]])','{$1}'))
        $nativeOutcome.Payload='returned'
        if(!(_TestTrackedServerProcess $script:State $prefix $tracked $target) -or [WinAPI]::GetForegroundWindow() -ne $hwnd -or
            ![object]::ReferenceEquals($tracked,$script:State.RunningServers[$prefix])){
            $nativeOutcome.Outcome='refused';$nativeOutcome.Selection='expected_instance_refused'
            $detail.Error='Server window ownership or focus changed after input. Enter withheld. Inspect before retrying.'
            return $(if($ReturnDetail){$detail}else{$false})
        }
        $nativeOutcome.Phase='enter';$nativeOutcome.Enter='attempted'
        [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
        $nativeOutcome.Enter='returned';$nativeOutcome.Outcome='returned';$nativeOutcome.Phase='complete'

        $detail.Success     = $true
        $detail.Method      = 'Window'
        $detail.ProcessName = $procName
        $detail.TargetPid   = $target.Id
        return $(if ($ReturnDetail) { $detail } else { $true })
    }
    catch {
        if($nativeOutcome.FailurePhase -eq 'none'){$nativeOutcome.FailurePhase=$nativeOutcome.Phase}
        if($nativeOutcome.Visibility -eq 'attempted'){$nativeOutcome.Visibility='threw_no_return'}
        if($nativeOutcome.Focus -eq 'attempted'){$nativeOutcome.Focus='threw_no_return'}
        if($nativeOutcome.Payload -eq 'attempted'){$nativeOutcome.Payload='threw'}
        if($nativeOutcome.Enter -eq 'attempted'){$nativeOutcome.Enter='threw'}
        $nativeOutcome.Outcome='threw'
        $detail.Error       = 'Window stdin call failed; game acknowledgement unobserved; command text withheld.'
        $detail.ProcessName = $procName
        return $(if ($ReturnDetail) { $detail } else { $false })
    }
    } finally {
        Complete-EccNativeOutcome $nativeOutcome $script:State
        $detail.Evidence=$nativeOutcome.Receipt
    }
}

# -----------------------------------------------------------------------------
#  HTTP COMMAND
# -----------------------------------------------------------------------------
function Invoke-ServerHttp {
    param(
        [string]$Prefix,
        [string]$Url,
        [string]$Method  = 'GET',
        [string]$Body    = '',
        [hashtable]$Headers = @{}
    )
    $httpDebug=New-EccActivityDebugState $script:State
    $httpClock=[Diagnostics.Stopwatch]::StartNew();$resp=$null;$reader=$null;$stream=$null
    $httpOwner=New-EccHttpResourceScope server_http $script:State
    Write-EccActivityDebug $httpDebug 'request' 'start' 'server-http-start'
    try {
        if(Test-EccBackupEndpoint ([uri]$Url).PathAndQuery){
            _Log "[$Prefix] ECC does not request server backups." -Level WARN
            return $null
        }
        $webReq = [System.Net.HttpWebRequest]::Create($Url)
        $webReq.AllowAutoRedirect = $false
        $webReq.Method = $Method
        foreach ($h in $Headers.Keys) { $webReq.Headers[$h] = $Headers[$h] }

        if ($Body -and $Method -ne 'GET') {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($Body)
            $webReq.ContentType   = 'application/json'
            $webReq.ContentLength = $bytes.Length
            $stream = $webReq.GetRequestStream()
            Add-EccHttpResource $httpOwner requestStream $stream
            $stream.Write($bytes, 0, $bytes.Length)
            Close-EccHttpResource $httpOwner requestStream -ThrowOnFailure
            $stream=$null
            Write-EccActivityDebug $httpDebug 'body' 'written' 'server-http-body-written' $bytes.Length
        }

        $resp   = $webReq.GetResponse()
        Add-EccHttpResource $httpOwner response $resp
        if([int]$resp.StatusCode -ge 300 -and [int]$resp.StatusCode -lt 400){
            _Log "[$Prefix] HTTP redirect refused. Configure the final game endpoint directly." -Level WARN
            return $null
        }
        $responseStream=$resp.GetResponseStream();Add-EccHttpResource $httpOwner responseStream $responseStream
        $reader = New-EccHttpResourceReader $httpOwner reader $responseStream
        $result = $reader.ReadToEnd()
        Close-EccHttpResource $httpOwner reader -ThrowOnFailure
        Close-EccHttpResource $httpOwner responseStream -ThrowOnFailure
        Write-EccActivityDebug $httpDebug 'request' 'success' 'server-http-response' ([long]$resp.StatusCode)
        _Log "[$Prefix] HTTP $Method -> OK (endpoint and payload withheld)."
        return $result
    }
    catch {
        $httpPrimary=$_;Set-EccHttpPrimary $httpOwner $httpPrimary
        $httpStatus=0
        try{
            $httpError=$httpPrimary.Exception
            while($httpError.InnerException -and -not $httpError.Response){$httpError=$httpError.InnerException}
            if($httpError.Response){$resp=$httpError.Response;Add-EccHttpResource $httpOwner errorResponse $resp;$httpStatus=[int]$resp.StatusCode}
        }catch{}
        Write-EccActivityDebug $httpDebug 'request' 'failed' 'server-http-failed' $httpStatus
        _Log "[$Prefix] HTTP command failed (HTTP status $httpStatus; endpoint and payload withheld)." -Level ERROR
        return $null
    }finally{
        Complete-EccHttpResourceScope $httpOwner -ThrowOnCleanupWithoutPrimary
        if($httpOwner.Last.unconfirmed -gt 0){Write-EccActivityDebug $httpDebug 'resources' 'unconfirmed' 'server-http-resources-unconfirmed'}
        elseif($httpOwner.Last.acquired -gt 0){Write-EccActivityDebug $httpDebug 'resources' 'close-returned' 'server-http-close-calls-returned'}
        else{Write-EccActivityDebug $httpDebug 'resources' 'none-acquired' 'server-http-no-resources-acquired'}
        Write-EccActivityDebug $httpDebug 'duration' 'finished' 'server-http-ms' $httpClock.ElapsedMilliseconds
    }
}

# -----------------------------------------------------------------------------
#  CUSTOM SCRIPT
# -----------------------------------------------------------------------------
function Invoke-CustomScript {
    param([string]$Prefix, [string]$ScriptPath)

    $prefix  = $Prefix.ToUpper()
    $profile = _GetProfile $prefix
    $folder  = $profile.FolderPath

    if (-not [System.IO.Path]::IsPathRooted($ScriptPath)) {
        $ScriptPath = Join-Path $folder $ScriptPath
    }

    if (-not (Test-Path $ScriptPath)) {
        try{[Ecc.Diagnostics]::CustomScriptOutcome('missing','unknown','not_invoked',$null,$null,'not_received')}catch{}
        _Log "[$($profile.GameName)] Script not found: $ScriptPath" -Level ERROR
        return $false
    }

    $scriptKind=if($ScriptPath -match '\.bat$'){'batch'}else{'direct'}
    $scriptExit=$null;$scriptPipeline=$null;$scriptRelease='not_received'
    try {
        try{[Ecc.Diagnostics]::CustomScriptOutcome('invoked',$scriptKind,'attempted',$null,$null,$scriptRelease)}catch{}
        if ($ScriptPath -match '\.bat$') {
            $scriptProcess=Start-Process cmd.exe -ArgumentList "/c `"$ScriptPath`"" -WorkingDirectory $folder -Wait -PassThru
            # The wait/return contract is unchanged. Observing and releasing the
            # optional process wrapper cannot turn a returned action into failure.
            if($null -ne $scriptProcess){
                try{$observedExit=$scriptProcess.ExitCode;if($observedExit -is [int]){$scriptExit=$observedExit}}catch{$scriptExit=$null}
                try{$scriptProcess.Dispose();$scriptRelease='returned'}catch{$scriptRelease='unconfirmed'}
            }
        } else {
            & $ScriptPath
            $scriptPipeline=$?
        }
        try{[Ecc.Diagnostics]::CustomScriptOutcome('returned',$scriptKind,$(if($null -ne $scriptExit){'exit_known'}else{'exit_unknown'}),$scriptExit,$scriptPipeline,$scriptRelease)}catch{}
        if($null -ne $scriptExit){_Log "[$($profile.GameName)] Script process returned with exit code $scriptExit; game action is not verified: $ScriptPath"}
        else{_Log "[$($profile.GameName)] Script invocation returned; exit status is unknown: $ScriptPath"}
        return $true
    }
    catch {
        try{[Ecc.Diagnostics]::CustomScriptOutcome('failed',$scriptKind,'failed',$null,$null,$scriptRelease)}catch{}
        _Log "[$($profile.GameName)] Script failed: $_" -Level ERROR
        return $false
    }
}

# -----------------------------------------------------------------------------
#  INTERNAL: Execute save
# -----------------------------------------------------------------------------
function _ExecuteSave {
    param([string]$Prefix, [object]$Profile,$ExpectedPzBinding,[switch]$Maintenance)
    if($script:State.DesktopTrackLaunch -and !(Test-EccDesktopShutdownTarget $Prefix $Profile $script:State.RunningServers[$Prefix])){return $false}
    if($Maintenance){& $script:State.DesktopMaintenanceCheck $Prefix $Profile}
    if($Profile.KnownGame -eq 'Hytale' -or (_TestProfileGame $Profile Satisfactory)){return $false}
    $saveMethod = _CoalesceStr $Profile.SaveMethod 'none'
    if($ExpectedPzBinding -and $saveMethod -notin @('stdin','none')){throw 'Expected-instance PZ save requires the owned stdin transport.'}
    switch ($saveMethod) {
        'stdin' {
            # Try StdinSaveCommand first, then StdinSave as fallback (older profiles)
            $saveCmd = ''
            if ($null -ne $Profile.StdinSaveCommand -and "$($Profile.StdinSaveCommand)".Trim() -ne '') {
                $saveCmd = $Profile.StdinSaveCommand.Trim()
            } elseif ($null -ne $Profile.StdinSave -and "$($Profile.StdinSave)".Trim() -ne '') {
                $saveCmd = $Profile.StdinSave.Trim()
            }
            if ($saveCmd) {
                if($ExpectedPzBinding -and $saveCmd -cne 'save'){throw 'Expected-instance PZ save requires the authored save command.'}
                _Log "[$($Profile.GameName)] Sending the configured save command via stdin."
                if($ExpectedPzBinding){return _SendExpectedPzCommand $Prefix $ExpectedPzBinding $saveCmd}
                if($Maintenance -or ($script:State.DesktopTrackLaunch -and $Profile.KnownGame -eq 'Hytale') -or
                    $Profile.KnownGame -in 'Ark','Rust','Terraria' -or $Profile.EditionId -eq 'bed' -or $Profile.Executable -match '(^|[\\/])bedrock_server\.exe$'){
                    return Send-ServerStdin -Prefix $Prefix -Command $saveCmd -OwnedOnly
                }
                return Send-ServerStdin -Prefix $Prefix -Command $saveCmd
            } else {
                _Log "[$($Profile.GameName)] No StdinSaveCommand configured - skipping stdin save" -Level WARN
                return $false
            }
        }
        'http'  {
            $result = Invoke-ServerHttp -Prefix $Prefix -Url $Profile.SaveHttpUrl
            return $null -ne $result
        }
        'rest' {
            # Palworld REST save
            $Resthost = $Profile.RestHost
            $port = $Profile.RestPort
            $pass = $Profile.RestPassword

            _Log "[$($Profile.GameName)] Sending REST save request..."
            if($Maintenance){
                $restHost=if($Profile.RestHost -eq '::1'){'[::1]'}else{'127.0.0.1'}
                if(!$port){$port=8212}
            }

            $result = Invoke-PalworldRestRequest `
                -RestHost $restHost `
                -Port $port `
                -Password $pass `
                -Endpoint '/v1/api/save' `
                -Method 'POST' `
                -Profile $Profile `
                -ReturnMeta -DesktopLocal:$Maintenance

            # The documented acknowledgement is HTTP 200, with no required body.
            # Body truthiness misclassifies an empty successful response as failure.
            if ($result -and $result.Success -eq $true -and $result.Status -eq 200) {
                _Log "[$($Profile.GameName)] REST save acknowledged (HTTP 200)."
                return $true
            } else {
                $statusText=if($result -and $null -ne $result.Status){[string]$result.Status}else{'unavailable'}
                _Log "[$($Profile.GameName)] REST save FAILED (HTTP status: $statusText)." -Level WARN
                return $false
            }
        }

        default { return $false }
    }
}
Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)
function _GetProcessTreeIdentities {
    param([int]$RootPid,[long]$ExpectedStartedUtc=0)
    $treeDebug=New-EccActivityDebugState $script:State
    $treeClock=[Diagnostics.Stopwatch]::StartNew();$captured=0;$reused=0
    Write-EccActivityDebug $treeDebug 'capture' 'start' 'process-tree-capture-start'
    try{
    if($RootPid -le 0 -or $ExpectedStartedUtc -le 0){return @()}
    $root = Get-Process -Id $RootPid -ErrorAction SilentlyContinue
    if (-not $root) { Write-EccActivityDebug $treeDebug 'root' 'missing' 'process-tree-root-missing';return @() }
    # Process objects opened for identity inspection are not the owned launch
    # objects. Always release these temporary handles, including refused snapshots.
    try{$rootStarted=$root.StartTime.ToUniversalTime().Ticks}finally{$root.Dispose()}
    if($ExpectedStartedUtc -gt 0 -and $rootStarted -ne $ExpectedStartedUtc){Write-EccActivityDebug $treeDebug 'root' 'stale' 'process-tree-root-stale';return @()}
    # Capture creation identities before graceful stop; descendants may outlive a wrapper.
    $snapshot = @(Get-CimInstance Win32_Process -ErrorAction Stop)
    # A parent PID is reusable. Traverse only through a verified parent, never
    # through a missing or replaced node to its apparent grandchildren.
    $rows=@{};$children=@{}
    foreach($row in $snapshot){
        $number=[int]$row.ProcessId;$parent=[int]$row.ParentProcessId
        if($rows.ContainsKey($number)){$rows[$number]=$null;continue}
        $rows[$number]=$row
        if(!$children.ContainsKey($parent)){$children[$parent]=[Collections.Generic.List[int]]::new()}
        $children[$parent].Add($number)
    }
    $queue=[Collections.Generic.Queue[int]]::new();$queue.Enqueue($RootPid)
    $validated=@{}
    while($queue.Count){
        $processId=$queue.Dequeue()
        $row=$rows[$processId]
        if(!$row -or $row.CreationDate -isnot [datetime]){continue}
        $process = Get-Process -Id $processId -ErrorAction SilentlyContinue
        if($process) {
            try{
                $started=$process.StartTime.ToUniversalTime().Ticks
                if($processId -eq $RootPid -and $started -ne $rootStarted){Write-EccActivityDebug $treeDebug 'root' 'replaced' 'process-tree-root-replaced';continue}
                $observed=$row.CreationDate.ToUniversalTime().Ticks
                if($process.Id -ne $processId -or $process.HasExited -or
                    ($observed-$observed%10L) -ne ($started-$started%10L) -or
                    ($processId -ne $RootPid -and $started -lt $validated[[int]$row.ParentProcessId])){$reused++;continue}
                $validated[$processId]=$started
                foreach($child in $children[$processId]){if(!$validated.ContainsKey($child)){$queue.Enqueue($child)}}
                $captured++
                @{Pid=$process.Id;StartedUtc=$started}
            }finally{$process.Dispose()}
        }
    }
    if($reused){Write-EccActivityDebug $treeDebug 'children' 'reused' 'process-tree-child-reused' $reused}
    Write-EccActivityDebug $treeDebug 'capture' 'finished' 'process-tree-capture-finished' $captured
    }catch{Write-EccActivityDebug $treeDebug 'capture' 'failed' 'process-tree-capture-failed';throw}
    finally{Write-EccActivityDebug $treeDebug 'duration' 'finished' 'process-tree-capture-ms' $treeClock.ElapsedMilliseconds}
}
function _TestProcessIdentityAlive {
    param($Identity)
    $process = Get-Process -Id ([int]$Identity.Pid) -ErrorAction SilentlyContinue
    if(-not $process) { return $false }
    try {
        [void]$process.Handle
        if($process.HasExited){return $false}
        $started=$process.StartTime
        if($null -eq $started){return $false}
        return ($started.ToUniversalTime().Ticks -eq [long]$Identity.StartedUtc)
    } catch [InvalidOperationException] {return $false}
      catch [ArgumentException] {return $false}
      finally {$process.Dispose()}
}
function _StopProcessIdentities {
    param([object[]]$Identities,[string]$Prefix,$ExpectedEntry)
    foreach($identity in @($Identities | Sort-Object Pid -Descending)) {
        if(_TestProcessIdentityAlive $identity) {
            $process = Get-Process -Id ([int]$identity.Pid) -ErrorAction SilentlyContinue
            if(-not $process){continue}
            try {
            [void]$process.Handle
            if(-not $process.HasExited -and $process.StartTime.ToUniversalTime().Ticks -eq [long]$identity.StartedUtc) {
                if($Prefix -and (!([object]::ReferenceEquals($script:State.RunningServers[$Prefix],$ExpectedEntry)) -or
                    (_TestForeignServerPid $script:State $Prefix $process.Id))){
                    throw 'Process ownership changed before termination. Stop refused.'
                }
                $process.Kill()
                if(-not $process.WaitForExit(10000)) { throw "PID $($identity.Pid) did not exit after stop; ECC must remain open." }
            }
            } catch [InvalidOperationException] {if(-not $process.HasExited){throw}}
              finally {$process.Dispose()}
        }
    }
    foreach($identity in $Identities) { if(_TestProcessIdentityAlive $identity) { throw "PID $($identity.Pid) is still running; shutdown is unconfirmed." } }
}
function _KillProcessTree {
    param([int]$RootPid)
    # Historical PID-only caller. A number cannot establish a server owner.
    throw 'Use the tracked server stop action. A PID alone cannot authorize process termination.'
}

function _StartNativeCapturedOutput {
    param([string]$Prefix, [Ecc.PriorityLaunchJob]$Owner, [string]$Path)
    if(-not $script:State){throw 'Server manager is not initialized.'}
    if(-not $Owner -or $Owner.IsDisposed -or $Owner.IsResumed){throw 'Native capture must attach before launch resumes.'}
    $prefix=$Prefix.ToUpperInvariant()
    [Threading.Monitor]::Enter($script:State.SyncRoot)
    try {
        if(-not $script:State.ContainsKey('LogWriters')){$script:State.LogWriters=[hashtable]::Synchronized(@{})}
        if($script:State.LogWriters.ContainsKey($prefix)){throw "Previous capture for $prefix must be released before replacement."}
        # Publish ownership first so a failed attachment still has a cleanup path.
        $script:State.LogWriters[$prefix]=@{NativeOwner=$Owner;Process=$Owner.RootProcess;Path=$Path}
        if($script:ModuleRoot){$Owner.BindPortableGuard((Split-Path -Parent $script:ModuleRoot),('Ecc.Diagnostics' -as [type]))}
        $Owner.BeginCapture($Path)
    } finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
}

function _StartManagedCapturedOutput {
    param([string]$Prefix,$Process,[string]$Path)
    $owner=[Ecc.ManagedOutputCapture]::new($Process,$Path)
    if($script:ModuleRoot){$owner.BindPortableGuard((Split-Path -Parent $script:ModuleRoot),('Ecc.Diagnostics' -as [type]))}
    $capture=@{ManagedOwner=$owner;Process=$Process;Path=$Path}
    [Threading.Monitor]::Enter($script:State.SyncRoot)
    try{
        if($null -eq $script:State.LogWriters){$script:State.LogWriters=[hashtable]::Synchronized(@{})}
        if($script:State.LogWriters.ContainsKey($Prefix)){throw 'Previous output capture remains owned; managed attachment refused.'}
        $script:State.LogWriters[$Prefix]=$capture
    }finally{[Threading.Monitor]::Exit($script:State.SyncRoot)}
    try{$owner.Start()}finally{_ObserveNativeCaptureHealth $script:State $Prefix $capture}
}

function _ObserveNativeCaptureHealth {
    param([hashtable]$SharedState,[string]$Prefix,[hashtable]$Capture)
    # Reader threads publish a safe immutable fault; this existing monitor or
    # cleanup caller owns human delivery. Do not take the capture's I/O lock,
    # read pipe contents, log through its file, or retry a returned queue call.
    try {
        $kind=if($Capture.ContainsKey('ManagedOwner')){'managed'}else{'native'}
        $captureOwner=if($kind -eq 'managed'){$Capture.ManagedOwner}else{$Capture.NativeOwner}
        $fault=$captureOwner.CaptureFault
        if(-not $fault){return}
        $health=$null
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try {
            # A snapshot can outlive its dictionary binding. Never attribute a
            # stale fault to a replacement, or let monitor/cleanup both report it.
            if(-not [object]::ReferenceEquals($SharedState.LogWriters[$Prefix],$Capture) -or $Capture.CaptureHealth){return}
            $health=@{Generation=$captureOwner.Generation;Stream=$fault.Stream;Phase=$fault.Phase;FailureKind=$fault.FailureKind;
                StartedUtc=$fault.CaptureStartedUtc.ToString('o');FaultUtc=$fault.DetectedUtc.ToString('o');CaptureElapsedMs=$fault.CaptureElapsedMs;ReaderThreadId=$fault.ReaderThreadId;
                ObservedUtc=[datetime]::UtcNow.ToString('o');ObserverThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId;
                NoticeAttempted=$true;NoticeOutcome='Pending';RecCallOutcome='Unavailable';DebugOutcome='Suppressed';ReportingMs=0.0}
            # An older loaded owner can lack the optional timing and counters.
            # Its first fault must still reach the normal and recorder paths.
            if($kind -eq 'native'){
                try{
                    $health.DrainOnly=[bool]$fault.DrainOnly
                    $health.DetectedToObservationMs=$fault.ElapsedSinceDetectionMs()
                    $health.StdoutDiscardedBytes=$captureOwner.StdoutDiscardedBytes
                    $health.StderrDiscardedBytes=$captureOwner.StderrDiscardedBytes
                    $health.DrainFailures=$captureOwner.CaptureDrainFailures
                }catch{}
            }
            $Capture.CaptureHealth=$health
        } finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        # Claim before publication. A throwing sink may already have accepted
        # data; Unconfirmed is not permission for repeated notices on every poll.
        # Queued/Returned only describe calls, never disk persistence or paint.
        $clock=[Diagnostics.Stopwatch]::StartNew()
        try {
            $drain=if($kind -eq 'native' -and $health.DrainOnly){" ECC will try to drain further $($health.Stream) output without saving it."}else{''}
            try {$health.NoticeOutcome=_Log ('ECC {4} server output capture failed during {0} on {1} ({2}, capture {3}). Output may be incomplete.{5} ECC has not stopped the server. Capture ownership remains until cleanup succeeds.' -f $health.Phase,$health.Stream,$health.FailureKind,$health.Generation,$kind,$drain) -Level ERROR -PassThru}
            catch {$health.NoticeOutcome='Unconfirmed'}
            try {
                if('Ecc.Diagnostics' -as [type]){
                    [Ecc.Diagnostics]::Note($kind+'-capture-failed/'+$health.Generation+'/'+$health.Stream+'/'+$health.Phase+'/'+$health.FailureKind)
                    $health.RecCallOutcome='Returned'
                }
            } catch {$health.RecCallOutcome='Unconfirmed'}
            if(Test-EccHumanDebugEnabled $SharedState.Settings){
                try {$health.DebugOutcome=_Log ('ECC observed the first {10} output capture failure on calling thread {0}; reader thread {1} encountered it during {2}/{3}, {4:N1} ms after capture started. Capture start UTC {5}; fault UTC {6}; observation UTC {7}; capture {8}. The normal notice outcome is {9}; queue admission does not prove visible delivery or durable storage. Other-stream activity does not recover this failed capture.' -f $health.ObserverThreadId,$health.ReaderThreadId,$health.Stream,$health.Phase,$health.CaptureElapsedMs,$health.StartedUtc,$health.FaultUtc,$health.ObservedUtc,$health.Generation,$health.NoticeOutcome,$kind) -Level DEBUG -PassThru}
                catch {$health.DebugOutcome='Unconfirmed'}
            }
        } finally {$health.ReportingMs=$clock.Elapsed.TotalMilliseconds}
    } catch {} # Optional observation must not replace an original cleanup error.
}

function _PollNativeCaptureHealth {
    param([hashtable]$SharedState)
    # Bounded by the existing capture dictionary; no extra registry or watcher.
    # Copy bindings under the short ownership lock, then observe without it.
    try {
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try {
            $bindings=@(if($SharedState.LogWriters){foreach($key in @($SharedState.LogWriters.Keys)){
                $capture=$SharedState.LogWriters[$key]
                if($capture -is [hashtable] -and ($capture.ContainsKey('NativeOwner') -or $capture.ContainsKey('ManagedOwner'))){@{Prefix=$key;Capture=$capture}}
            }})
        } finally {[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        foreach($binding in $bindings){_ObserveNativeCaptureHealth $SharedState $binding.Prefix $binding.Capture}
    } catch {} # Health collection never interrupts the existing monitor work.
}

function _AssertNoRetainedOutputCapture {
    param([string]$Prefix)
    $retained=$false
    [Threading.Monitor]::Enter($script:State.SyncRoot)
    try {$retained=$script:State.LogWriters -and $script:State.LogWriters.ContainsKey($Prefix)}
    finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
    if(-not $retained){return}
    # No automatic cleanup or launch side effect. Optional reporting is fenced
    # so a broken queue/console/REC cannot admit replacement or mask refusal.
    try {_Log 'ECC refused a new server launch because a previous output-capture entry is still owned. Finish that capture cleanup before starting a replacement.' -Level WARN}catch{}
    try {_Log ('ECC launch admission on calling thread {0} found retained output-capture ownership. It refused before changing launch environment, files or processes; the existing owner remains available for cleanup.' -f [Threading.Thread]::CurrentThread.ManagedThreadId) -Level DEBUG}catch{}
    try {if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::Note('server-launch-refused-retained-capture')}}catch{}
    throw [InvalidOperationException]::new('Previous output capture remains owned; finish capture cleanup before launching a replacement server.')
}

function _PublishLegacyCaptureCleanup {
    param([hashtable]$Receipt,[ValidateSet('Start','End')][string]$Stage,[string]$Notice='')
    # Only authored categories and scalar call receipts leave this owner. The
    # private receipt also retains original errors; never serialize it to a log.
    try {
        if($Notice){
            $level=if($Notice -eq 'retained'){'WARN'}else{'INFO'}
            $reason=switch($Receipt.PrimaryPhase){
                'cancel-output' {'the stdout reader cancellation call did not return'}
                'cancel-error' {'the stderr reader cancellation call did not return'}
                'observe-exit' {'process exit could not be confirmed'}
                'flush' {'the writer flush did not return'}
                'dispose' {'the writer disposal did not return'}
                'bookkeeping' {'capture-entry removal did not return'}
                default {'a cleanup step did not return'}
            }
            $message=if($Notice -eq 'retained'){
                if($Receipt.Outcome -eq 'cancelled_retained'){'ECC managed server-output cleanup was cancelled: {0} (capture {1}). The capture entry and uncertain resources remain owned for an explicit retry; output completeness is unconfirmed.' -f $reason,$Receipt.Id}
                else{'ECC could not finish managed server-output cleanup: {0} (capture {1}). The capture entry and uncertain resources remain owned for an explicit retry; output completeness is unconfirmed.' -f $reason,$Receipt.Id}
            }else{
                'ECC retried managed server-output cleanup (capture {0}): the required cleanup calls returned and its capture entry was removed. This does not recover or verify earlier captured output.' -f $Receipt.Id
            }
            try {$Receipt.NoticeOutcome=_Log $message -Level $level -PassThru}catch{$Receipt.NoticeOutcome='Unconfirmed'}
        }
        if(-not (Test-EccHumanDebugEnabled $script:State.Settings)){return}
        $message=if($Stage -eq 'Start'){
            'ECC is cleaning up managed stdout/stderr on calling thread {0}, attempt {1}, capture {2}, REC span {3}. It requests reader cancellation, observes process exit when a process was supplied, then flushes and disposes the writer. Uncertain steps retain the capture entry; previously returned steps are not replayed.' -f $Receipt.ThreadId,$Receipt.Attempt,$Receipt.Id,$(if($Receipt.RecorderSpanId){$Receipt.RecorderSpanId}else{'not active'})
        }else{
            'ECC managed-output cleanup ended as {0} on calling thread {1}, attempt {2}, capture {3}: {4:N1} ms; cancellation output/error {5:N1}/{6:N1} ms, exit observation {7:N1} ms, writer flush/dispose {8:N1}/{9:N1} ms, bookkeeping {10:N1} ms. Primary failure phase {11}; additional cleanup failures {12}; entry removed {13}. Start UTC {14}; finish UTC {15}. These are cleanup call receipts, not complete output, handler detachment or heap-release proof.' -f $Receipt.Outcome,$Receipt.ThreadId,$Receipt.Attempt,$Receipt.Id,$Receipt.ElapsedMs,$Receipt.PhaseMs['cancel-output'],$Receipt.PhaseMs['cancel-error'],$Receipt.PhaseMs['observe-exit'],$Receipt.PhaseMs['flush'],$Receipt.PhaseMs['dispose'],$Receipt.PhaseMs['bookkeeping'],$Receipt.PrimaryPhase,$Receipt.SecondaryFailures.Count,$Receipt.EntryRemoved,$Receipt.StartedUtc,$Receipt.FinishedUtc
        }
        try {$Receipt[('Debug'+$Stage+'Outcome')]=_Log $message -Level DEBUG -PassThru}catch{$Receipt[('Debug'+$Stage+'Outcome')]='Unconfirmed'}
    } catch {} # Diagnostic failure cannot replace a cleanup cause or replay IO.
}

function _StopLegacyCapturedOutput {
    param([string]$Prefix,[hashtable]$Capture,[object]$Process=$null)
    # Status may have rebound the server entry to a child process. Its reader
    # APIs do not own this writer's callbacks. Prefer the capture's actual
    # process; the caller-supplied process is only a legacy missing-owner fallback.
    $proc=if($null -ne $Capture.Process){$Capture.Process}else{$Process};$writer=$Capture.Writer
    # Serialize attempts using the existing binding, without holding a shared
    # state lock across callbacks, process waits, writer IO or optional logging.
    [Threading.Monitor]::Enter($script:State.SyncRoot)
    try {
        if(-not [object]::ReferenceEquals($script:State.LogWriters[$Prefix],$Capture)){return}
        if(-not $Capture.CleanupState){
            $Capture.CleanupState=@{Id=[guid]::NewGuid().ToString('N');Attempt=0;InProgress=$false;ProcessOwner=$proc;
                OutputCancelReturned=$false;ErrorCancelReturned=$false;ProcessExitObserved=$false;FlushReturned=$false;DisposeReturned=$false;FailureNoticed=$false}
        }
        $owner=$Capture.CleanupState
        if($owner.InProgress){throw 'Managed output cleanup is already in progress; capture ownership retained.'}
        if(-not [object]::ReferenceEquals($owner.ProcessOwner,$proc)){throw 'Managed output cleanup process changed; original capture ownership retained.'}
        $owner.InProgress=$true;$owner.Attempt++
    } finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
    $clock=[Diagnostics.Stopwatch]::StartNew();$span=$null
    $receipt=@{Id=$owner.Id;Attempt=$owner.Attempt;StartedUtc=[datetime]::UtcNow.ToString('o');FinishedUtc='';ThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId;
        Outcome='retained';PrimaryPhase='none';PrimaryFailure=$null;SecondaryFailures=[Collections.Generic.List[object]]::new();
        PhaseMs=@{};AttemptedPhases=[Collections.Generic.List[string]]::new();ElapsedMs=0.0;ObserverMs=0.0;EntryRemoved=$false;
        ProcessProvided=($null -ne $proc);NoticeOutcome='NotRequested';DebugStartOutcome='Suppressed';DebugEndOutcome='Suppressed';RecorderFailures=0;RecorderSpanId=''}
    $Capture.CleanupReceipt=$receipt
    # Each step observes its own failure so a second reader-cancellation error
    # cannot mask the first. No writer release follows uncertain cancellation
    # calls, exit observation or flush. A cancellation call's return is not
    # handler detachment or proof that every callback/line finished. This legacy
    # producer is unchanged. Retried calls are explicit caller retries only.
    $runStep={
        param([string]$Phase,[scriptblock]$Action)
        $step=$null
        try {if('Ecc.Diagnostics' -as [type]){$step=[Ecc.Diagnostics]::Begin(('capture:legacy-cleanup:'+ $Phase),'ServerManager.psm1:_StopCapturedOutput',$(if($span){$span.Id}else{$null}))}}catch{$receipt.RecorderFailures++}
        $phaseClock=[Diagnostics.Stopwatch]::StartNew();$receipt.AttemptedPhases.Add($Phase)
        try {& $Action;if($step){$step.Outcome='returned'}}
        catch {
            if(-not $receipt.PrimaryFailure){$receipt.PrimaryFailure=$_;$receipt.PrimaryPhase=$Phase}else{$receipt.SecondaryFailures.Add($_)}
            try {if($step){$step.Outcome='failed';[Ecc.Diagnostics]::Error($step,'cleanup-step-failed',$Phase)}}catch{$receipt.RecorderFailures++}
        } finally {
            $receipt.PhaseMs[$Phase]=$phaseClock.Elapsed.TotalMilliseconds
            try {if($step){[Ecc.Diagnostics]::End($step)}}catch{$receipt.RecorderFailures++}
        }
    }
    try {
        try {
            if('Ecc.Diagnostics' -as [type]){
                $span=[Ecc.Diagnostics]::Begin('capture:legacy-cleanup','ServerManager.psm1:_StopCapturedOutput',$null)
                if($span){$receipt.RecorderSpanId=$span.Id;[Ecc.Diagnostics]::Note('legacy-capture-cleanup/'+$owner.Id+'/attempt/'+$owner.Attempt)}
            }
        }catch{$receipt.RecorderFailures++}
        _PublishLegacyCaptureCleanup $receipt Start
        if($null -ne $proc){
            if(-not $owner.OutputCancelReturned){& $runStep 'cancel-output' {$proc.CancelOutputRead();$owner.OutputCancelReturned=$true}}
            if(-not $owner.ErrorCancelReturned){& $runStep 'cancel-error' {$proc.CancelErrorRead();$owner.ErrorCancelReturned=$true}}
            if(-not $owner.ProcessExitObserved){& $runStep 'observe-exit' {
                # Invoke the accessor explicitly: PowerShell property adaptation
                # can turn a throwing getter into an absent value. Unknown exit
                # must not become a confirmed exit or discard its original cause.
                if(-not $proc.get_HasExited() -and -not $proc.WaitForExit(2000)){
                    throw [InvalidOperationException]::new('Managed capture process exit is unconfirmed after the cleanup wait; ownership retained.')
                }
                $owner.ProcessExitObserved=$true
            }}
        }
        if(-not $receipt.PrimaryFailure -and $null -ne $writer){
            if(-not $owner.FlushReturned){& $runStep 'flush' {$writer.Flush();$owner.FlushReturned=$true}}
            if(-not $receipt.PrimaryFailure -and -not $owner.DisposeReturned){& $runStep 'dispose' {$writer.Dispose();$owner.DisposeReturned=$true}}
        }
        if(-not $receipt.PrimaryFailure){& $runStep 'bookkeeping' {
            [Threading.Monitor]::Enter($script:State.SyncRoot)
            try {
                if([object]::ReferenceEquals($script:State.LogWriters[$Prefix],$Capture)){
                    $script:State.LogWriters.Remove($Prefix) | Out-Null;$receipt.EntryRemoved=$true
                }
            } finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
            $receipt.Outcome=if($receipt.EntryRemoved){'cleanup_calls_returned'}else{'calls_returned_binding_changed'}
        }}
    } catch {
        if(-not $receipt.PrimaryFailure){$receipt.PrimaryFailure=$_;$receipt.PrimaryPhase='owner'}else{$receipt.SecondaryFailures.Add($_)}
    } finally {
        if($receipt.PrimaryFailure){$receipt.Outcome=if($receipt.PrimaryFailure.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled_retained'}else{'failed_retained'}}
        $receipt.FinishedUtc=[datetime]::UtcNow.ToString('o');$receipt.ElapsedMs=$clock.Elapsed.TotalMilliseconds
        $observer=[Diagnostics.Stopwatch]::StartNew()
        try {
            $notice=''
            if($receipt.PrimaryFailure -and -not $owner.FailureNoticed){$owner.FailureNoticed=$true;$notice='retained'}
            elseif(-not $receipt.PrimaryFailure -and $owner.FailureNoticed -and $receipt.EntryRemoved){$notice='retry-returned'}
            _PublishLegacyCaptureCleanup $receipt End $notice
            try {
                if($span){
                    $span.Outcome=if($receipt.Outcome -eq 'cancelled_retained'){'cancelled'}elseif($receipt.PrimaryFailure){'failed'}else{$receipt.Outcome}
                    if($receipt.PrimaryFailure){[Ecc.Diagnostics]::Error($span,'cleanup-failed',$receipt.PrimaryPhase)}
                }
            }catch{$receipt.RecorderFailures++}
            finally {try {if($span){[Ecc.Diagnostics]::End($span)}}catch{$receipt.RecorderFailures++}}
        } finally {
            $receipt.ObserverMs=$observer.Elapsed.TotalMilliseconds
            [Threading.Monitor]::Enter($script:State.SyncRoot)
            try {$owner.InProgress=$false}finally{[Threading.Monitor]::Exit($script:State.SyncRoot)}
        }
    }
    if($receipt.PrimaryFailure){
        # Keep both original ErrorRecords private. A reporting or later cleanup
        # failure never becomes the thrown primary; no raw cause enters REC.
        try {$receipt.PrimaryFailure.Exception.GetBaseException().Data['Ecc.LegacyCaptureCleanupReceipt']=$receipt}catch{}
        throw $receipt.PrimaryFailure
    }
}

function _StopCapturedOutput {
    param([string]$Prefix, [object]$Process = $null)

    if (-not $script:State -or -not $script:State.ContainsKey('LogWriters')) { return }
    if (-not $script:State.LogWriters.ContainsKey($Prefix)) { return }

    $capture = $script:State.LogWriters[$Prefix]
    if ($null -eq $capture) {
        try { $script:State.LogWriters.Remove($Prefix) | Out-Null } catch { }
        return
    }

    if($capture -is [hashtable] -and $capture.ContainsKey('NativeOwner')) {
        $owner=$capture.NativeOwner
        if($owner -isnot [Ecc.PriorityLaunchJob]){throw "Invalid native capture owner for ${Prefix}; capture retained."}
        # Drain only: lifecycle code must stop the owned processes separately.
        # Timeout keeps the reader/writer and dictionary entry available for retry.
        # Report before waiting, and again after the drain in case its last read
        # failed. The shared first-observation claim prevents duplicate notices.
        _ObserveNativeCaptureHealth $script:State $Prefix $capture
        try {$owner.CompleteCapture(5000)}
        finally {
            _ObserveNativeCaptureHealth $script:State $Prefix $capture
            # A timeout leaves both readers owned. Sample their progress on
            # this attempt without publishing another notice or claiming EOF.
            try{if($capture.CaptureHealth){
                $capture.CaptureHealth.StdoutDiscardedBytes=$owner.StdoutDiscardedBytes
                $capture.CaptureHealth.StderrDiscardedBytes=$owner.StderrDiscardedBytes
                $capture.CaptureHealth.DrainFailures=$owner.CaptureDrainFailures
            }}catch{} # Preserve any original drain or disposal failure.
        }
        [Threading.Monitor]::Enter($script:State.SyncRoot)
        try {
            if([object]::ReferenceEquals($script:State.LogWriters[$Prefix],$capture)){$script:State.LogWriters.Remove($Prefix) | Out-Null}
        } finally {[Threading.Monitor]::Exit($script:State.SyncRoot)}
        return
    }

    if($capture -is [hashtable] -and $capture.ContainsKey('ManagedOwner')) {
        $owner=$capture.ManagedOwner
        if($owner -isnot [Ecc.ManagedOutputCapture]){throw 'Invalid managed capture owner; capture retained.'}
        _ObserveNativeCaptureHealth $script:State $Prefix $capture
        try{$owner.CompleteCapture(5000)}finally{_ObserveNativeCaptureHealth $script:State $Prefix $capture}
        [Threading.Monitor]::Enter($script:State.SyncRoot)
        try{if([object]::ReferenceEquals($script:State.LogWriters[$Prefix],$capture)){$script:State.LogWriters.Remove($Prefix)|Out-Null}}
        finally{[Threading.Monitor]::Exit($script:State.SyncRoot)}
        return
    }

    if($capture -isnot [hashtable]){
        # Older bare-writer entries gain the same retained retry owner before IO.
        $binding=@{Writer=$capture;Process=$Process}
        [Threading.Monitor]::Enter($script:State.SyncRoot)
        try {
            if(-not [object]::ReferenceEquals($script:State.LogWriters[$Prefix],$capture)){return}
            $script:State.LogWriters[$Prefix]=$binding;$capture=$binding
        }finally{[Threading.Monitor]::Exit($script:State.SyncRoot)}
    }
    _StopLegacyCapturedOutput $Prefix $capture $Process
}

function Complete-EccServerResources {
    param([hashtable]$SharedState)
    Initialize-ServerManager -SharedState $SharedState
    if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches.Count){throw 'Failed suspended launch ownership remains; release its exact owner before completing server cleanup.'}
    if($SharedState.RunningServers.Count -or $SharedState.FikaHeadlessManagers.Count){throw 'Server resources cannot be released while tracked processes remain.'}
    if($SharedState.PriorityLaunchJobs -and $SharedState.PriorityLaunchJobs.Count){throw 'Native launch ownership must be stopped and released before server resources are released.'}
    foreach($prefix in @($SharedState.LogWriters.Keys)){_StopCapturedOutput -Prefix $prefix}
    foreach($prefix in @($SharedState.StdinHandles.Keys)){
        $stream=$SharedState.StdinHandles[$prefix]
        if($stream -is [IDisposable]){$stream.Dispose()}
        $SharedState.StdinHandles.Remove($prefix)
    }
}

function New-EccMinecraftPauseGuard {
    param($Owner,$Profile,$Entry)
    # Only recognise the server-pack start.bat -> start.ps1 -> java chain.
    # An unknown launcher always gets the ordinary no-kill wait.
    if($Profile.KnownGame -ne 'Minecraft' -or $Profile.Executable -ne 'start.bat'){return}
    $root=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
    if($root.StartsWith('\\') -or [IO.DriveInfo]::new($root.Substring(0,1)).DriveType -ne 'Fixed'){return}
    $log=Join-Path $root 'logs\latest.log'
    if($Entry.ServerLogPath -ne $log -or ![IO.File]::Exists($log)){return}
    $settings=Join-Path $root 'variables.txt'
    $launcher=Join-Path $root 'start.ps1'
    if([IO.FileInfo]::new($settings).Length -gt 262144 -or [IO.FileInfo]::new($launcher).Length -gt 524288){return}
    $vars=[IO.File]::ReadAllText($settings)
    $scriptText=[IO.File]::ReadAllText($launcher)
    if($vars -notmatch '(?m)^\s*WAIT_FOR_USER_INPUT=true\s*$' -or $vars -notmatch '(?m)^\s*RESTART=false\s*$' -or
       $scriptText -notmatch 'RawUI\.ReadKey' -or $scriptText -notmatch '(?s)WaitForUserInput.{0,64}true.{0,64}PauseScript\s*\}\s*exit 0'){return}
    $shell=$null;$java=$null
    foreach($m in $Owner.Snapshot()){
        $p=[Diagnostics.Process]::GetProcessById($m.Pid)
        try{
            [void]$p.Handle
            if(!$Owner.VerifyMember($m.Pid,$m.StartedUtc)){return}
            if($p.Id -eq $Owner.CreatedProcessId){
                if($p.MainModule.FileName -ne "$env:SystemRoot\System32\cmd.exe"){return}
            }elseif($p.ProcessName -in 'java','javaw'){
                if($java){return}
                $java=$m
            }elseif($p.ProcessName -eq 'powershell'){
                if($shell -or $p.MainModule.FileName -ne "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"){return}
                $shell=$m
            }elseif($p.ProcessName -ne 'conhost'){return}
        }finally{$p.Dispose()}
    }
    if(!$shell -or !$java){return}
    $command=Get-CimInstance Win32_Process -Filter "ProcessId = $($shell.Pid)" -Property ParentProcessId,CommandLine -OperationTimeoutSec 2 -ErrorAction Stop
    if($command.ParentProcessId -ne $Owner.CreatedProcessId -or $command.CommandLine -notmatch '\bstart\.ps1\b'){return}
    $file=[IO.FileInfo]::new($log)
    return @{Shell=$shell;Java=$java;Log=$log;Offset=$file.Length;Created=$file.CreationTimeUtc;Since=$null;Released=$false}
}

function Update-EccMinecraftPauseGuard {
    param($Owner,$Guard,$Members,$Prefix)
    if(!$Guard -or $Guard.Released){return 'inactive'}
    if($Members.Pid -contains $Guard.Java.Pid){return 'waiting'}
    if($Members.Pid -notcontains $Guard.Shell.Pid){return 'inactive'}
    # Allow normal post-save cleanup. Never target Java or stop a process tree.
    if(!$Guard.Since){$Guard.Since=[Diagnostics.Stopwatch]::StartNew()}
    if($Guard.Since.Elapsed.TotalSeconds -lt 3){return 'launcher'}
    $file=[IO.FileInfo]::new($Guard.Log)
    if($file.CreationTimeUtc -ne $Guard.Created -or $file.Length -le $Guard.Offset){return 'refused'}
    $stream=[IO.File]::Open($Guard.Log,'Open','Read','ReadWrite, Delete')
    try{
        $stream.Position=[Math]::Max([long]$Guard.Offset,[long]($stream.Length-262144))
        $bytes=[byte[]]::new(262144)
        $count=$stream.Read($bytes,0,$bytes.Length)
        if([Text.Encoding]::UTF8.GetString($bytes,0,$count) -notmatch '(?m)^\[[^\r\n\]]+\] \[Server thread/INFO\] \[net\.minecraft\.server\.MinecraftServer/\]: ThreadedAnvilChunkStorage: All dimensions are saved\r?$'){return 'refused'}
    }finally{$stream.Dispose()}
    $shell=$Guard.Shell
    $proc=[Diagnostics.Process]::GetProcessById($shell.Pid)
    try{
        [void]$proc.Handle
        $birth=$proc.StartTime.ToUniversalTime().Ticks
        if(($birth-($birth%10L)) -ne $shell.StartedUtc -or $proc.MainModule.FileName -ne "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"){return 'refused'}
        foreach($m in $Owner.Snapshot()){
            if($m.Pid -eq $shell.Pid -or $m.Pid -eq $Owner.CreatedProcessId){continue}
            $other=[Diagnostics.Process]::GetProcessById($m.Pid)
            try{if($other.ProcessName -ne 'conhost'){return 'refused'}}finally{$other.Dispose()}
        }
        if(!$Owner.VerifyMember($shell.Pid,$shell.StartedUtc)){return 'refused'}
        $proc.Kill()
        $Guard.Released=$true
        _Log "[$Prefix] Graceful shutdown: Minecraft saved all dimensions and Java exited. Closed only the launcher configured to wait for a keypress."
        return 'released'
    }finally{$proc.Dispose()}
}

function Wait-EccGracefulExit {
    param($Owner, [string]$Prefix, [int]$Seconds,$Guard,$Entry,$Profile)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $gameGoneAt=$null
    try {
        _Log "[$Prefix] Graceful shutdown requested. Waiting up to $Seconds seconds for saves, backups and owned processes to finish."
        # The launcher may exit before Java. Only the kernel job can confirm the whole tree exited.
        $wrapperStatus='inactive'
        while(($members=@($Owner.Snapshot())).Count){
            if($Entry -and $script:State.DesktopTrackLaunch){
                try{$view=Get-EccOwnedGameView $Owner $Entry $Profile $Prefix $members}
                catch{$view=$null}
                if($view.Pending){
                    if($null -eq $gameGoneAt){$gameGoneAt=$clock.Elapsed.TotalSeconds}
                    $wrapperStatus='launcher'
                    if(!$Guard -or ($clock.Elapsed.TotalSeconds-$gameGoneAt) -gt 5){
                        _Log "[$Prefix] Game exited. Remaining launcher is tracked separately. New starts are blocked until it exits."
                        return
                    }
                }else{$gameGoneAt=$null}
            }
            if($Guard){
                try{$wrapperStatus=Update-EccMinecraftPauseGuard $Owner $Guard $members $Prefix}
                catch{$wrapperStatus='refused'}
                if($wrapperStatus -eq 'refused'){
                    _Log "[$Prefix] Graceful shutdown: unable to verify launcher cleanup. Check the launcher console and game log." -Level WARN
                    $Guard=$null
                }
            }
            if($script:State.DesktopShutdownPump){
                $null=& $script:State.DesktopShutdownPump $Prefix 'waiting' $Seconds $clock.Elapsed.TotalSeconds $wrapperStatus
            }
            if($clock.Elapsed.TotalSeconds -ge $Seconds){
                if(!@($Owner.Snapshot()).Count){break}
                throw [IO.InvalidDataException]::new("Shutdown still pending after $Seconds seconds. Check the game log for saves or backups. ECC kept tracking the server and did not force it closed. Wait for exit before restarting.")
            }
            if($script:State.DesktopShutdownPump){Start-Sleep -Milliseconds 40}
            else{Start-Sleep -Milliseconds 250}
        }
        _Log "[$Prefix] Graceful shutdown confirmed. The game exited without forced termination and no launch processes remain."
    } catch {
        _Log "[$Prefix] Graceful shutdown unconfirmed. Check the server log before retrying. No force stop was issued." -Level ERROR
        throw
    } finally {
        _Log "[$Prefix] Graceful shutdown wait took $($clock.ElapsedMilliseconds) ms." -Level DEBUG
    }
}

function _ExecuteStop {
    param([string]$Prefix, [object]$Profile,$ExpectedPzBinding,[switch]$Maintenance)
    $prefix     = $Prefix.ToUpper()
    $gate=_GetServerLifecycleGate $prefix
    [Threading.Monitor]::Enter($gate)
    $nativeStopOutcome=$null
    try {
    if($ExpectedPzBinding){_AssertExpectedPzInstance $prefix $ExpectedPzBinding}
    $stopMethod = _CoalesceStr $Profile.StopMethod 'processKill'
    # Reject before any lifecycle work. A transport refusal must not trigger
    # Classic's process termination fallback or discard ownership.
    if(($stopMethod -eq 'stdin' -and (Test-EccBackupCommand $Profile.StdinStopCommand)) -or
       ($stopMethod -eq 'http' -and (Test-EccBackupEndpoint ([uri]$Profile.StopHttpUrl).PathAndQuery))){
        throw [IO.InvalidDataException]::new('ECC does not request server backups. Check the stop command.')
    }
    if($stopMethod -eq 'stdin' -and (_TestProfileGame $Profile Satisfactory) -and
       (Test-EccSatisfactorySaveCommand $Profile.StdinStopCommand)){
        throw [IO.InvalidDataException]::new('Satisfactory stop commands cannot select save slots. Use the Shutdown API.')
    }
    if($stopMethod -eq 'ctrlc'){$nativeStopOutcome=New-EccNativeOutcome console_signal;$nativeStopOutcome.Stop='not_attempted'}
    $nativeBinding=if($script:State.PriorityLaunchJobs){$script:State.PriorityLaunchJobs[$prefix+':Server']}else{$null}
    $ownedEdition=$Profile.KnownGame -in 'Ark','Rust','Terraria' -or $Profile.EditionId -eq 'bed' -or $Profile.Executable -match '(^|[\\/])bedrock_server\.exe$'
    if($stopMethod -eq 'manual' -or ($ownedEdition -and (!$nativeBinding.Owner -or $stopMethod -ne 'stdin' -or [string]::IsNullOrWhiteSpace($Profile.StdinStopCommand)))){
        throw [IO.InvalidDataException]::new('No verified console stop is available. Save and exit through the game. No process termination attempted.')
    }
    $ownedHytale=$script:State.DesktopTrackLaunch -and $Profile.KnownGame -eq 'Hytale'
    if($ownedHytale -and (!$nativeBinding.Owner -or $stopMethod -ne 'stdin' -or $Profile.StdinStopCommand -ne 'stop')){
        throw [IO.InvalidDataException]::new('Hytale requires an owned console stop. No process termination attempted.')
    }
    if($Maintenance){
        if(!$nativeBinding -or !$script:State.DesktopTrackLaunch -or !$script:State.RunningServers[$prefix]){
            throw [IO.InvalidDataException]::new('The maintenance target was lost before shutdown.')
        }
        if($Profile.KnownGame -eq 'Palworld'){$stopMethod='PalworldMaintenance'}
        elseif($stopMethod -notin 'stdin','SatisfactoryApi'){throw [IO.InvalidDataException]::new('Graceful shutdown required.')}
    }
    if($nativeBinding){
        $nativeStatus=_GetNativeServerStatus $prefix
        if($nativeStatus.RunningKnown -eq $false){throw 'Game process identity is uncertain. ECC retained ownership and sent no stop command.'}
        if($Maintenance -and (!$nativeStatus.Running -or $nativeStatus.RunningKnown -eq $false -or !$script:State.RunningServers[$prefix])){
            throw [IO.InvalidDataException]::new('The maintenance target exited or became uncertain before the stop command.')
        }
        if(-not $nativeStatus.Running){return}
    }

    if (-not $script:State.RunningServers.ContainsKey($prefix)) {
        try {
            [void](Sync-RunningServersFromProcesses -SharedState $script:State)
        } catch {
            _LogThrottled -Key "SyncRunningServers::ExecuteStop::${prefix}" -Msg "[$($Profile.GameName)] Failed to sync running servers before stop execution: $($_.Exception.Message)" -Level WARN -WindowSeconds 30
        }
    }

    if (-not $script:State.RunningServers.ContainsKey($prefix)) {
        # Nothing to stop; server already gone
        _Log "[$($Profile.GameName)] Stop requested but no RunningServers entry for $prefix (already offline)." -Level WARN
        return
    }

    $entry = $script:State.RunningServers[$prefix]
    if (-not $entry) {
        # Entry removed between check and read
        return
    }

    if($nativeBinding){$entry.StopProcessIdentities=@(_GetNativeStopIdentities $nativeBinding.Owner)}
    elseif(-not $entry.ContainsKey('StopProcessIdentities')) {
        $expectedStart=if($ExpectedPzBinding){[long]$ExpectedPzBinding.StartedUtc}
            elseif($entry.Process -and $entry.Process.Id -eq $entry.Pid){$entry.Process.StartTime.ToUniversalTime().Ticks}
            elseif(!$entry.Process -and $entry.StartTime){([datetime]$entry.StartTime).ToUniversalTime().Ticks}
            else{0L}
        $entry['StopProcessIdentities'] = @(_GetProcessTreeIdentities -RootPid ([int]$entry.Pid) -ExpectedStartedUtc $expectedStart)
    }
    if(!$entry.StopProcessIdentities.Count){
        $entry.Remove('StopProcessIdentities')|Out-Null
        throw 'No verified stop identity remains. ECC retained the server entry for review.'
    }
    _Log "[$($Profile.GameName)] Stop debug: method='$stopMethod' pid='$($entry.Pid)'" -Level DEBUG

    $desktopJob=($null -ne $nativeBinding -and $script:State.DesktopTrackLaunch)
    $gracefulJob=($null -ne $nativeBinding -and ($stopMethod -eq 'stdin' -or $desktopJob))
    $rootIdentity=@($entry.StopProcessIdentities | Where-Object { $_.Pid -eq $entry.Pid })
    if(-not $rootIdentity.Count -or -not (_TestProcessIdentityAlive $rootIdentity[0])) {
        # A dead wrapper or reused PID must not receive signals intended for the old server.
        if($nativeStopOutcome){$nativeStopOutcome.Selection='identity_changed';$nativeStopOutcome.Outcome='refused'}
        if($gracefulJob){
            throw [IO.InvalidDataException]::new('Server identity changed. ECC retained ownership and refused to terminate the remaining processes.')
        }
        $stopMethod='capturedOnly'
    }
    elseif($rootIdentity.Count -and -not $nativeBinding) {
        # Capture descendants created during the save wait before stopping the root.
        $latest=@(_GetProcessTreeIdentities -RootPid ([int]$entry.Pid) -ExpectedStartedUtc $rootIdentity[0].StartedUtc)
        $entry.StopProcessIdentities=@($entry.StopProcessIdentities)+$latest
    }
    if(![object]::ReferenceEquals($entry,$script:State.RunningServers[$prefix]) -or (_TestForeignServerPid $script:State $prefix $entry.Pid)){
        throw 'Stop refused because the tracked server changed or has another owner.'
    }
    foreach($member in $entry.StopProcessIdentities){
        if(_TestForeignServerPid $script:State $prefix $member.Pid){throw 'Stop tree overlaps another server. Stop refused.'}
    }
    if($script:State.DesktopTrackLaunch -and !(Test-EccDesktopShutdownTarget $prefix $Profile $script:State.RunningServers[$prefix])){
        if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited before stop dispatch.')}
        return
    }
    if($Maintenance){& $script:State.DesktopMaintenanceCheck $prefix $Profile}
    if($desktopJob -and $stopMethod -in 'processName','processKill'){$stopMethod='ownedGame'}
    switch ($stopMethod) {
        'PalworldMaintenance' {
            if(!$Maintenance){throw [IO.InvalidDataException]::new('Maintenance reservation required.')}
            $address=if($Profile.RestHost -eq '::1'){'[::1]'}else{'127.0.0.1'}
            $port=if($Profile.RestPort){[int]$Profile.RestPort}else{8212}
            $r=Invoke-PalworldRestRequest -RestHost $address -Port $port -Password $Profile.RestPassword -Profile $Profile -DesktopLocal -ReturnMeta -Method POST -Endpoint '/v1/api/shutdown' -Body @{waittime=1;message='Scheduled maintenance'}
            if(!$r.Success -or $r.Status -ne 200){throw [IO.InvalidDataException]::new('Palworld REST shutdown was not acknowledged. No fallback attempted.')}
            Wait-EccGracefulExit -Owner $nativeBinding.Owner -Prefix $prefix -Seconds 180 -Entry $entry -Profile $Profile
            break
        }
        'ownedGame' {
            # A configured process stop applies only to verified game members.
            # Never expand the target to include shells or post-game backups.
            $verified=@($entry.DesktopRoleView.Games|ForEach-Object {"$($_.Pid):$($_.StartedUtc)"})
            $targets=@($entry.StopProcessIdentities|Where-Object {
                $ticks=[long]$_.StartedUtc
                "$($_.Pid):$($ticks-($ticks%10L))" -in $verified
            })
            if(!$targets.Count -or $targets.Count -ne $verified.Count){throw 'Game target changed. Configured process stop withheld.'}
            _Log "[$prefix] Applying configured process stop to verified game PID(s) $($targets.Pid -join ', '). Launcher and backup processes excluded."
            _StopProcessIdentities -Identities $targets -Prefix $prefix -ExpectedEntry $entry
            Wait-EccGracefulExit -Owner $nativeBinding.Owner -Prefix $prefix -Seconds 180 -Entry $entry -Profile $Profile
        }
        'stdin' {
            # Managed jobs retain ownership on timeout. Only the legacy path below can escalate.
            $guard=$null
            if($gracefulJob){
                try{$guard=New-EccMinecraftPauseGuard $nativeBinding.Owner $Profile $entry}
                catch{_Log "[$prefix] Graceful shutdown: launcher identity could not be verified. Automatic launcher cleanup disabled." -Level WARN}
            }
            $stdinSent = $false
            if(!(Test-EccDesktopShutdownTarget $prefix $Profile $entry)){
                if($Maintenance){throw [IO.InvalidDataException]::new('The maintenance target exited before stop delivery.')}
                return
            }
            try {
                if($ExpectedPzBinding){$stdinSent=[bool](_SendExpectedPzCommand $prefix $ExpectedPzBinding $Profile.StdinStopCommand)}
                elseif($Maintenance -or $ownedHytale -or $ownedEdition){$stdinSent=[bool](Send-ServerStdin -Prefix $prefix -Command $Profile.StdinStopCommand -OwnedOnly)}
                else{$stdinSent = [bool](Send-ServerStdin -Prefix $prefix -Command $Profile.StdinStopCommand)}
            } catch {
                if($ExpectedPzBinding){throw}
                $stdinSent = $false
            }
            if($gracefulJob){
                if(!$stdinSent){
                    throw [IO.InvalidDataException]::new('Stop delivery was not confirmed. Check server output before retrying. ECC did not force the process closed.')
                }
                $seconds=180
                $configured=0
                if([int]::TryParse([string]$Profile.GracefulStopSeconds,[ref]$configured) -and $configured -ge 10 -and $configured -le 480){$seconds=$configured}
                Wait-EccGracefulExit -Owner $nativeBinding.Owner -Prefix $prefix -Seconds $seconds -Guard $guard -Entry $entry -Profile $Profile
                if($script:State.DesktopTrackLaunch -and $entry.DesktopRoleView.Pending -and @($nativeBinding.Owner.Snapshot()).Count){return}
                break
            }
            if (-not $stdinSent) {
                _Log "[$($Profile.GameName)] Graceful stdin stop command could not be delivered after reload/rehydration. Falling back to forced stop if the process stays alive." -Level WARN
            }
            $proc = $null
            try {
                $proc = Get-Process -Id $entry.Pid -ErrorAction Stop
            } catch {
                $proc = $null
            }
            if ($proc) {
                try{
                    $proc.WaitForExit(10000) | Out-Null
                    if (-not $proc.HasExited) {_StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry}
                }finally{$proc.Dispose()}
            }
        }
        'ctrlc' {
            # Graceful Valheim shutdown using CTRL+C
            $nativeStopOutcome.Phase='selection';$nativeStopOutcome.Stop='interrupted';$nativeStopOutcome.Selection='no_process';$nativeStopOutcome.Outcome='refused'
            $proc = $null
            try {
                $proc = Get-Process -Id $entry.Pid -ErrorAction Stop
            } catch {
                $proc = $null
            }
            if ($proc) {
                try{
                [void]$proc.Handle
                if($proc.StartTime.ToUniversalTime().Ticks -ne [long]$rootIdentity[0].StartedUtc){$nativeStopOutcome.Selection='identity_changed';continue}
                $nativeStopOutcome.Selection='captured_identity';$nativeStopOutcome.Identity='creation_checked';$nativeStopOutcome.Candidates=1L

                # Import GenerateConsoleCtrlEvent
                $nativeStopOutcome.Phase='signal_setup'
                $sig = '[DllImport("kernel32.dll")] public static extern bool GenerateConsoleCtrlEvent(uint dwCtrlEvent, uint dwProcessGroupId);'
                $kernel = Add-Type -MemberDefinition $sig -Name "Kernel32" -Namespace Win32 -PassThru

                # CTRL_C_EVENT = 0
                $nativeStopOutcome.Phase='signal';$nativeStopOutcome.Signal='attempted'
                $signalAccepted=$kernel::GenerateConsoleCtrlEvent(0, $proc.Id)
                $nativeStopOutcome.Signal=if($signalAccepted){'returned_true'}else{'returned_false'}
                $nativeStopOutcome.Outcome='returned';$nativeStopOutcome.Phase='stop_wait'

                # Give Valheim time to save and exit
                Start-Sleep -Seconds 10

                # If still running, force kill
                if (-not $proc.HasExited) {
                    $nativeStopOutcome.Phase='force_fallback'
                    _Log "[$($Profile.GameName)] Process remains after console-signal wait; applying the existing forced-stop fallback. Signal acceptance does not confirm game save or acknowledgement."
                    _StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry
                }
                }finally{$proc.Dispose()}
            }
        }
        'processName' {
            # Kill by the actual game process name defined in the profile
            # This handles cases where we launched via cmd/bat wrapper
            $procName = _CoalesceStr $Profile.ProcessName ''
            if ($procName) {
                foreach ($identity in @($entry.StopProcessIdentities)) {
                    if(-not (_TestProcessIdentityAlive $identity)){continue}
                    $t=Get-Process -Id ([int]$identity.Pid) -ErrorAction SilentlyContinue
                    if(-not $t){continue}
                    try {
                        [void]$t.Handle
                        if($t.StartTime.ToUniversalTime().Ticks -ne [long]$identity.StartedUtc -or $t.ProcessName -ine $procName){continue}
                        if(![object]::ReferenceEquals($entry,$script:State.RunningServers[$prefix]) -or (_TestForeignServerPid $script:State $prefix $t.Id)){
                            throw [IO.InvalidDataException]::new('Server ownership changed before the named process stop.')
                        }
                        $t.Kill()
                        _Log "[$($Profile.GameName)] Killed process '$procName' (PID $($t.Id))"
                    } catch [IO.InvalidDataException] {throw} catch {
                        _Log "[$($Profile.GameName)] Could not kill '$procName' (PID $($t.Id)): $_" -Level WARN
                    }finally{$t.Dispose()}
                }
            }
            # Also kill the launcher wrapper PID just in case, but only when the
            # tracked PID still looks like it belongs to this profile. A stale
            # rehydrated entry must never let one profile kill another server.
            $shouldKillTrackedPid = $false
            $trackedProc=$null
            try {
                $trackedProc = Get-Process -Id $entry.Pid -ErrorAction Stop
                $trackedName = ''
                try { $trackedName = $trackedProc.ProcessName } catch { $trackedName = '' }

                if ($procName -and $trackedName -ieq $procName) {
                    $shouldKillTrackedPid = $true
                } elseif ($trackedName -in @('cmd','powershell','pwsh')) {
                    $shouldKillTrackedPid = $true
                } else {
                    $folderPath = ''
                    $procPath = ''
                    $cmdLine = ''
                    try { $folderPath = [Environment]::ExpandEnvironmentVariables((_CoalesceStr $Profile.FolderPath '')) } catch { $folderPath = (_CoalesceStr $Profile.FolderPath '') }
                    try { $procPath = "$($trackedProc.Path)" } catch { $procPath = '' }
                    try {
                        $cim = Get-CimInstance Win32_Process -Filter "ProcessId = $($trackedProc.Id)" -ErrorAction Stop
                        if ($cim) {
                            if (-not $procPath) { $procPath = "$($cim.ExecutablePath)" }
                            $cmdLine = "$($cim.CommandLine)"
                        }
                    } catch { }

                    $needleFolder = if ($folderPath) { $folderPath.TrimEnd('\') } else { '' }
                    if ($needleFolder) {
                        if ($procPath -and $procPath.StartsWith($needleFolder, [System.StringComparison]::OrdinalIgnoreCase)) {
                            $shouldKillTrackedPid = $true
                        } elseif ($cmdLine -and $cmdLine.IndexOf($needleFolder, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                            $shouldKillTrackedPid = $true
                        }
                    }
                }
            } catch { $shouldKillTrackedPid = $false }finally{if($trackedProc){$trackedProc.Dispose()}}

            if ($shouldKillTrackedPid) {
                _StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry
            } else {
                _Log "[$($Profile.GameName)] Skipped killing tracked PID $($entry.Pid): it does not match this profile." -Level WARN
            }
        }
        'http' {
            $httpMethod = _CoalesceStr $Profile.StopHttpMethod 'POST'
            if($null -eq (Invoke-ServerHttp -Prefix $prefix -Url $Profile.StopHttpUrl -Method $httpMethod)){
                throw [IO.InvalidDataException]::new('HTTP stop was not confirmed. Check the endpoint and server before retrying.')
            }
            Start-Sleep -Seconds 5
        }
        'SatisfactoryApi' {
            # Request shutdown only. The response cannot confirm a native save.
            $sfHost  = if ($null -ne $Profile.SatisfactoryApiHost) { $Profile.SatisfactoryApiHost } else { '127.0.0.1' }
            $sfPort  = if ($null -ne $Profile.SatisfactoryApiPort) { [int]$Profile.SatisfactoryApiPort } else { 7777 }
            $sfToken = if ($null -ne $Profile.SatisfactoryApiToken) { $Profile.SatisfactoryApiToken } else { '' }

            _Log "[$($Profile.GameName)] Sending Shutdown via Satisfactory API..."
            $r = Invoke-SatisfactoryApiRequest -Host $sfHost -Port $sfPort -Token $sfToken -Function 'Shutdown' -DesktopLocal:$Maintenance
            if($desktopJob){
                if(!$r.Success){throw [IO.InvalidDataException]::new('Satisfactory API shutdown not confirmed. ECC did not force a stop.')}
                Wait-EccGracefulExit -Owner $nativeBinding.Owner -Prefix $prefix -Seconds 180 -Entry $entry -Profile $Profile
                break
            }
            if ($r.Success) {
                _Log "[$($Profile.GameName)] API Shutdown sent - waiting for process to exit..."
                $proc = $null
                try {
                    $proc = Get-Process -Id $entry.Pid -ErrorAction Stop
                } catch {
                    $proc = $null
                }
                if ($proc) { try{$proc.WaitForExit(15000) | Out-Null}finally{$proc.Dispose()} }
            } else {
                _Log "[$($Profile.GameName)] API Shutdown failed ($($r.Error)) - falling back to processKill." -Level WARN
            }
            # Always clean up with kill in case API shutdown did not fully terminate
            _StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry
        }
        default {
            # processKill - kill the wrapper PID and its entire child tree
            _StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry
        }
    }

    # Keep tracking and handles on failure; a stop request is not completion.
    if($desktopJob -and @($nativeBinding.Owner.Snapshot()).Count){
        if($entry.DesktopRoleView.Pending){return}
        throw 'Owned processes still present. ECC retained ownership.'
    }
    if($nativeStopOutcome){$nativeStopOutcome.Phase='stop_finalize';$nativeStopOutcome.Stop='interrupted'}
    if(!$gracefulJob){_StopProcessIdentities -Identities @($entry.StopProcessIdentities) -Prefix $prefix -ExpectedEntry $entry}
    if(![object]::ReferenceEquals($entry,$script:State.RunningServers[$prefix])){throw 'Server tracking changed during stop. The replacement entry was preserved.'}
    if($ExpectedPzBinding -and (_TestProcessIdentityAlive @{Pid=$ExpectedPzBinding.ProcessId;StartedUtc=$ExpectedPzBinding.StartedUtc})){
        $entry.Remove('StopProcessIdentities')|Out-Null
        throw 'Expected PZ process is still running; shutdown completion and resource release are refused.'
    }
    if($nativeBinding){Stop-EccPriorityLaunchJob -SharedState $script:State -Prefix $prefix -Source Server}
    # Release capture/stream/process resources before dropping the entry. Failures remain retryable.
    $entryLock=$null;$stdinLock=$null
    if($ExpectedPzBinding){
        $entryLock=$script:State.RunningServers.SyncRoot;$stdinLock=$script:State.StdinHandles.SyncRoot
        [Threading.Monitor]::Enter($entryLock);[Threading.Monitor]::Enter($stdinLock)
    }
    try {
    if($ExpectedPzBinding -and (-not [object]::ReferenceEquals($script:State.RunningServers[$prefix],$ExpectedPzBinding.Entry) -or
        -not [object]::ReferenceEquals($script:State.StdinHandles[$prefix],$ExpectedPzBinding.Stdin))){throw 'PZ ownership changed during stop; replacement handles and entry were preserved.'}
    _StopCapturedOutput -Prefix $prefix -Process $entry.Process
    if($script:State.StdinHandles.ContainsKey($prefix)) {
        $stream=$script:State.StdinHandles[$prefix]
        if($stream -is [IDisposable]){$stream.Dispose()}
        $script:State.StdinHandles.Remove($prefix)
    }
    if($entry.Process -is [IDisposable]){$entry.Process.Dispose()}
    # Cleanup only after the captured process tree has exited.
    if ($script:State.RunningServers.ContainsKey($prefix)) {
        $script:State.RunningServers.Remove($prefix)
    }
    _ClearPendingAutoRestart -Prefix $prefix
    _ClearPendingScheduledRestart -Prefix $prefix
    if ($script:State.StdinHandles.ContainsKey($prefix)) {
        $script:State.StdinHandles.Remove($prefix)
    }
    _ClearServerSessionCaches -Prefix $prefix -SharedState $script:State
    } finally {
        if($stdinLock){[Threading.Monitor]::Exit($stdinLock)}
        if($entryLock){[Threading.Monitor]::Exit($entryLock)}
    }
    if($nativeStopOutcome){$nativeStopOutcome.Stop='adapter_returned';$nativeStopOutcome.Phase='complete'}
    } catch {
        if($nativeStopOutcome){$nativeStopOutcome.Outcome='threw';$nativeStopOutcome.FailurePhase=$nativeStopOutcome.Phase;if($nativeStopOutcome.Signal -eq 'attempted'){$nativeStopOutcome.Signal='threw'}}
        throw
    } finally {
        [Threading.Monitor]::Exit($gate)
        if($nativeStopOutcome){
            # Published ownership is separate from signal acceptance and native exit.
            try{$nativeStopOutcome.Ownership=if($script:State.RunningServers.ContainsKey($prefix)){'present'}else{'absent'}}catch{$nativeStopOutcome.Ownership='unknown'}
            Complete-EccNativeOutcome $nativeStopOutcome $script:State
        }
    }
}

# -----------------------------------------------------------------------------
#  PALWORLD REST STATE POLLER
# -----------------------------------------------------------------------------
function _GetPalworldRoster($Value) {
    if($Value -is [string]){
        # Retain [] and [one] in Windows PowerShell. Repeated JSON keys
        # otherwise silently replace earlier rows or completeness markers.
        if($Value.Length -gt 1MB -or $Value -notmatch '^\s*[\[{]' -or
           $Value -match '"[^"\r\n]*\\u[0-9a-f]{4}[^"\r\n]*"\s*:'){throw 'Invalid REST player list.'}
        $keys=@{}
        foreach($m in [regex]::Matches($Value,'(?i)"(players|count|total|totalPlayers|totalCount|playerCount|currentPlayers|numPlayers|partial|isPartial|complete|rosterComplete|truncated|hasMore|success)"\s*:')){
            $key=$m.Groups[1].Value
            if($keys.ContainsKey($key)){return}
            $keys[$key]=$true
        }
        if($Value -match '"roster"\s*:'){return}
        $envelope=ConvertFrom-Json -InputObject ('{"roster":'+$Value+'}') -ErrorAction Stop
        if(@($envelope.PSObject.Properties).Count -ne 1){return}
        $Value=$envelope.roster
    }
    if($Value -is [array]){$rows=$Value}
    elseif($Value -is [Collections.IDictionary] -or $Value -is [pscustomobject]){
        $rows=$Value.players
        if($rows -isnot [array]){return}
        $fields=if($Value -is [Collections.IDictionary]){$Value.Keys}else{$Value.PSObject.Properties.Name}
        foreach($field in $fields){
            $item=$Value.$field
            switch($field){
                'players' {}
                {$_ -in 'count','total','totalPlayers','totalCount','playerCount','currentPlayers','numPlayers'} {
                    if(($item -isnot [int] -and $item -isnot [long]) -or $item -ne $rows.Count){return}
                }
                {$_ -in 'complete','rosterComplete','success'} {if($item -isnot [bool] -or !$item){return}}
                {$_ -in 'partial','isPartial','truncated','hasMore'} {if($item -isnot [bool] -or $item){return}}
                # Unsupported metadata (including cursors, errors and paging)
                # cannot establish completeness, especially for an empty list.
                default {return}
            }
        }
    }else{return}
    foreach($row in $rows){
        if(($row -isnot [Collections.IDictionary] -and $row -isnot [pscustomobject]) -or
            $row.name -isnot [string] -or !$row.name.Trim()){return}
    }
    @{players=$rows}
}
function _TestPalworldPollCurrent($SharedState,$Key,$Attempt){
    $owner=_PlayerEvidenceOwner $SharedState $Key
    $owner.OwnerId -eq $Attempt.OwnerId -and $owner.Poll.RequestId -eq $Attempt.RequestId
}
function _TestPalworldRosterReady($SharedState,$Key){
    $owner=_PlayerEvidenceOwner $SharedState $Key
    if(!$owner.SessionTicks -or $owner.Poll.Result -ne 'success' -or $owner.Poll.Source -ne 'rest' -or
       !$owner.Poll.RequestId -or $owner.Poll.RequestId -ne $owner.Receipt.RequestId -or
       $owner.Receipt.At -isnot [datetime] -or $owner.Receipt.At.ToUniversalTime().Ticks -lt $owner.SessionTicks){return $false}
    $age=((Get-Date)-$owner.Receipt.At).TotalSeconds
    $age -ge 0 -and $age -le 30
}
function Update-PalworldRestState {
    param(
        [object]$Profile,
        [hashtable]$SharedState,
        [string]$Prefix = ''
    )

    # Avoid PowerShell automatic variable $resthost
    $restHost = $Profile.RestHost
    $restPort = $Profile.RestPort
    $restPass = $Profile.RestPassword
    # Do not log REST passwords; keep secrets out of logs.

    # Track consecutive REST failures for diagnostics and retry scheduling.
    $pfx = if ($Prefix) { $Prefix.ToUpper() } else { ($Profile.Prefix).ToUpper() }
    $attempt=_StartPlayerPoll $SharedState $pfx rest
    $readiness=New-EccReadinessEvidence
    $stateRequestEvidence=@{};$playersRequestEvidence=@{}
    if (-not $SharedState.RestFailCounts.ContainsKey($pfx)) { $SharedState.RestFailCounts[$pfx] = 0 }
    if (-not $SharedState.ContainsKey('PalworldStateByPrefix')) {
        $SharedState['PalworldStateByPrefix'] = [hashtable]::Synchronized(@{})
    }
    if (-not $SharedState.ContainsKey('PalworldPlayersByPrefix')) {
        $SharedState['PalworldPlayersByPrefix'] = [hashtable]::Synchronized(@{})
    }

    # Query server state
    $stateOk = $false
    $statusEndpoint = ''
    if ($Profile -and $Profile.RestStatusEndpoint) {
        $statusEndpoint = [string]$Profile.RestStatusEndpoint
    } elseif ($Profile -and -not (_TestProfileGame -Profile $Profile -KnownGame 'Palworld')) {
        $statusEndpoint = '/v1/api/server/info'
    }

    if (-not [string]::IsNullOrWhiteSpace($statusEndpoint)) {
        $readiness.StateSchema='not_returned';$readiness.StateAuth='unconfirmed'
        $stateResp = Invoke-PalworldRestRequest `
            -RestHost $restHost `
            -Port $restPort `
            -Password $restPass `
            -Endpoint $statusEndpoint `
            -Method 'GET' `
            -Profile $Profile `
            -RequestEvidence $stateRequestEvidence
        if(!(_TestPalworldPollCurrent $SharedState $pfx $attempt)){return}

        if ($null -ne $stateResp) {
            try {
                if ($stateResp -is [string]) {
                    $trim = $stateResp.Trim()
                    if ($trim.StartsWith('{') -or $trim.StartsWith('[')) {
                        $serverInfo = $trim | ConvertFrom-Json -ErrorAction Stop
                        $stateOk = $true
                    } else {
                        $readiness.StateSchema='invalid_text'
                    }
                } else {
                    $serverInfo = $stateResp
                    $stateOk = $true
                }
            } catch {
                $readiness.StateSchema='parse_failed'
            }
        }
    }

    # Query players
    $readiness.PlayersAuth='unconfirmed'
    $playersResp = Invoke-PalworldRestRequest `
        -RestHost $restHost `
        -Port $restPort `
        -Password $restPass `
        -Endpoint '/v1/api/players' `
        -Method 'GET' `
        -Profile $Profile `
        -RequestEvidence $playersRequestEvidence

    if(!(_TestPalworldPollCurrent $SharedState $pfx $attempt)){return}
    if($stateOk){$SharedState.PalworldStateByPrefix[$pfx]=$serverInfo}
    $playersOk=$false
    try{
        $players=_GetPalworldRoster $playersResp
        $shape=Get-EccReadinessShape $players -Roster
        $readiness.PlayersSchema=$shape.Shape
        $latency=((Get-Date)-$attempt.Started).TotalSeconds
        if($shape.Shape -eq 'roster_array' -and $latency -ge 0 -and $latency -le 10){
            $playerCount=[int]$shape.Count
            $names=@($players.players|ForEach-Object {$_.name})
            _SetLatestPlayersSnapshot -Prefix $pfx -Names $names -Count $playerCount -SharedState $SharedState -Source rest -Attempt $attempt
            if(!(_TestPalworldPollCurrent $SharedState $pfx $attempt)){return}
            if(_TestPalworldRosterReady $SharedState $pfx){
                $SharedState.PalworldPlayersByPrefix[$pfx]=$players
                $playersOk=$true
            }
        }
    }catch{$readiness.PlayersSchema='parse_failed'}
    if(!$playersOk){
        if(!(_TestPalworldPollCurrent $SharedState $pfx $attempt)){return}
        if($readiness.PlayersSchema -eq 'roster_array'){$readiness.PlayersSchema='unrecognized'}
        $SharedState.PalworldPlayersByPrefix.Remove($pfx)
        if($SharedState.PalworldFeedState){$SharedState.PalworldFeedState.Remove($pfx)}
        $reason=if($null -eq $playersResp){'transport_failed'}else{'invalid_roster'}
        _PlayerPollResult $SharedState $pfx $reason rest $attempt
    }

    if($stateRequestEvidence.Count){$readiness.StateAuth=$stateRequestEvidence.Authentication;$readiness.StateStatus=$stateRequestEvidence.Status}
    if($playersRequestEvidence.Count){$readiness.PlayersAuth=$playersRequestEvidence.Authentication;$readiness.PlayersStatus=$playersRequestEvidence.Status}
    if($stateOk){$shape=Get-EccReadinessShape $SharedState.PalworldStateByPrefix[$pfx];$readiness.StateSchema=$shape.Shape}
    if($playersOk){$shape=Get-EccReadinessShape $SharedState.PalworldPlayersByPrefix[$pfx] -Roster;$readiness.PlayersSchema=$shape.Shape;$readiness.ReportedPlayers=$shape.Count}
    if (!$playersOk -and (_TestProfileGame -Profile $Profile -KnownGame 'Palworld')){
        # A metadata endpoint or listening socket can outlive the game. Keep
        # that evidence for diagnostics, without dispatching a ready event.
        if($SharedState.RestJoinableNotified){$SharedState.RestJoinableNotified.Remove($pfx)}
        if($SharedState.RunningServers[$pfx] -and $SharedState.ServerRuntimeState[$pfx].Code -in 'online','starting','idle_wait','waiting_first_player'){
            Set-ServerRuntimeState -Prefix $pfx -State unknown -Badge UNKNOWN -Detail 'Waiting for a fresh complete Palworld REST roster. Idle shutdown paused.' -SharedState $SharedState
        }
        if($stateOk){
            $readiness.Source='api_response';$readiness.Policy='no_promotion'
            Publish-EccReadinessEvidence $readiness $SharedState $pfx
            $SharedState.RestFailCounts[$pfx]=[int]$SharedState.RestFailCounts[$pfx]+1
            return
        }
    }
    if ($stateOk -or $playersOk) {
        $readiness.Source=if($readiness.PlayersSchema -eq 'roster_array'){'api_roster'}else{'api_response'};$readiness.Policy='rest_response'
        Publish-EccReadinessEvidence $readiness $SharedState $pfx
        $readinessDetail=Get-EccReadinessSummary $readiness.Source
        $SharedState.RestFailCounts[$pfx] = 0

        # Preserve existing promotion policy; qualify its evidence and reuse the
        # existing notification flag for one notice in this availability episode.
        if (-not $SharedState.ContainsKey('RestJoinableNotified')) {
            $SharedState['RestJoinableNotified'] = [hashtable]::Synchronized(@{})
        }
        if (-not $SharedState.RestJoinableNotified.ContainsKey($pfx)) {
            $SharedState.RestJoinableNotified[$pfx] = $true
            $gameName = if ($Profile.GameName) { $Profile.GameName } else { $pfx }
            Set-JoinableServerRuntimeState -Prefix $pfx -Detail $readinessDetail -SharedState $SharedState
            _Log "[$gameName] $readinessDetail"
            _GameLog -Prefix $pfx -Line "[REST] $readinessDetail"
            _SendDiscordLifecycleWebhook -Profile $Profile -Prefix $pfx -Event 'joinable' -Tag 'JOINABLE' -Values @{ReadinessKind=$readiness.Source} -SharedState $SharedState | Out-Null
        }

        if($playersOk){
        try {
            if (-not $SharedState.ContainsKey('PalworldFeedState')) {
                $SharedState['PalworldFeedState'] = [hashtable]::Synchronized(@{})
            }



            $last = $null
            if ($SharedState.PalworldFeedState.ContainsKey($pfx)) {
                $last = $SharedState.PalworldFeedState[$pfx]
            }
            if ($null -eq $last -or $last.PlayerCount -ne $playerCount) {
                _GameLog -Prefix $pfx -Line "[PLAYERS] Online: $playerCount"
                $SharedState.PalworldFeedState[$pfx] = @{ PlayerCount = $playerCount }

                Set-ObservedPlayersServerRuntimeState -Prefix $pfx -Count $playerCount -SharedState $SharedState -EvidenceSource rest_aggregate
            }
        } catch { }
        }
    } else {
        if ($SharedState.ContainsKey('PalworldStateByPrefix') -and $SharedState.PalworldStateByPrefix.ContainsKey($pfx)) {
            $SharedState.PalworldStateByPrefix.Remove($pfx)
        }
        $SharedState.RestFailCounts[$pfx] = [int]$SharedState.RestFailCounts[$pfx] + 1

        # Listener evidence can help diagnose credential or endpoint failures.
        $restPortListening = $false
        if (_TestProfileGame -Profile $Profile -KnownGame 'Palworld') {
            try {
                $restPortNumber = 0
                if ([int]::TryParse("$restPort", [ref]$restPortNumber) -and $restPortNumber -gt 0) {
                    $listeners=@(Get-NetTCPConnection -LocalPort $restPortNumber -State Listen -ErrorAction Stop)
                    $restPortListening=$listeners.Count -gt 0
                    Set-EccReadinessListenerEvidence $readiness $listeners $SharedState.RunningServers[$pfx]
                }else{
                    $readiness.Listener='invalid_config'
                }
            } catch { $restPortListening = $false;$readiness.Listener='query_failed' }
        }
        $readiness.Source=if($restPortListening){'port_listener'}else{'unavailable'}
        if(!(_TestPalworldPollCurrent $SharedState $pfx $attempt)){return}
        $readiness.Policy='no_promotion'
        Publish-EccReadinessEvidence $readiness $SharedState $pfx
        if($SharedState.ContainsKey('RestJoinableNotified') -and $SharedState.RestJoinableNotified.ContainsKey($pfx)){
            $SharedState.RestJoinableNotified.Remove($pfx)
        }
    }
}


# -----------------------------------------------------------------------------
#  AUTO-RESTART MONITOR
# -----------------------------------------------------------------------------
# -----------------------------------------------------------------------------
#  Scheduled auto-save reporting
# -----------------------------------------------------------------------------
function _WriteAutoSaveNotice {
    param($SharedState,$Profile,[string]$Prefix,[string]$Message,[string]$Level='INFO',[string]$DiscordEvent)
    # These observers are independent. A queue may throw after admission.
    # Never resend a notice or change the save decision based on its return.
    try { _Log "[$($Profile.GameName)] $Message" -Level $Level }
    catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
    if (-not $DiscordEvent) { return }
    try {
        if ($null -eq $SharedState.WebhookQueue) {
            Set-EccDiagnosticPublication $SharedState ServerManager Unavailable
            return 'unavailable'
        }
        $notice=New-DiscordGameMessage -Profile $Profile -Prefix $Prefix -Event $DiscordEvent
        if ([string]::IsNullOrWhiteSpace($notice)) { return 'unavailable' }
        _Webhook $notice
        return 'returned'
    } catch {
        Set-EccDiagnosticPublication $SharedState ServerManager Failed
        return 'unconfirmed'
    }
}

# Called by the monitor for running profiles. An initial visit seeds the clock.
function _CheckAutoSave {
    param([string]$Prefix, [object]$Profile, [hashtable]$SharedState)

    # Global enable gate
    $globalEnabled = $true
    if ($SharedState.Settings -and $SharedState.Settings.ContainsKey('AutoSaveEnabled')) {
        $globalEnabled = [bool]$SharedState.Settings.AutoSaveEnabled
    }
    if (-not $globalEnabled) { return }

    # Per-profile enable gate (opt-out)
    if ($null -ne $Profile.AutoSaveEnabled -and -not [bool]$Profile.AutoSaveEnabled) { return }

    # No save method - nothing to do
    $saveMethod = _CoalesceStr $Profile.SaveMethod 'none'
    if ($saveMethod -in 'none','SatisfactoryApi' -or $Profile.KnownGame -eq 'Hytale' -or (_TestProfileGame $Profile Satisfactory)) { return }

    # Determine interval (profile overrides global)
    $intervalMin = 30
    if ($SharedState.Settings -and $SharedState.Settings.ContainsKey('AutoSaveIntervalMinutes')) {
        $v = 0
        if ([int]::TryParse("$($SharedState.Settings.AutoSaveIntervalMinutes)", [ref]$v) -and $v -gt 0) {
            $intervalMin = $v
        }
    }
    if ($null -ne $Profile.AutoSaveIntervalMinutes) {
        $v = 0
        if ([int]::TryParse("$($Profile.AutoSaveIntervalMinutes)", [ref]$v) -and $v -gt 0) {
            $intervalMin = $v
        }
    }

    $now=Get-Date
    $receipt=$null
    # Reserve the interval before calling observers or transport. A throw
    # after dispatch can have game-side effects. A slow active request still
    # owns its slot if another monitor visit crosses the next interval.
    if (-not $SharedState.ContainsKey('LastAutoSave')) {
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try {
            if (-not $SharedState.ContainsKey('LastAutoSave')) { $SharedState.LastAutoSave=[hashtable]::Synchronized(@{}) }
        } finally { [Threading.Monitor]::Exit($SharedState.SyncRoot) }
    }
    $timers=$SharedState.LastAutoSave
    # Session cleanup removes individual entries from this synchronized table.
    # Share its lock so retirement cannot interleave with a reservation.
    [Threading.Monitor]::Enter($timers.SyncRoot)
    try {
        if ($SharedState.AutoSaveInFlight -and $SharedState.AutoSaveInFlight.ContainsKey($Prefix)) { return }
        $entry=if ($SharedState.RunningServers) { $SharedState.RunningServers[$Prefix] }
        if ($null -eq $entry) { return }
        $seeded=-not $timers.ContainsKey($Prefix)
        if (-not $seeded) {
            $previousSaveAt=[datetime]$timers[$Prefix]
            if (($now-$previousSaveAt).TotalMinutes -lt $intervalMin) { return }
            if (-not $SharedState.ContainsKey('AutoSaveInFlight')) { $SharedState.AutoSaveInFlight=@{} }
            $active=$SharedState.AutoSaveInFlight
            $clock=[Diagnostics.Stopwatch]::StartNew()
            $receipt=@{Id=[guid]::NewGuid().ToString('N');StartedUtc=[datetime]::UtcNow;Request='not_dispatched';StartNotice='not_attempted';ResultNotice='not_attempted'}
        }
        $timers[$Prefix]=$now
        if ($receipt) { $active[$Prefix]=$receipt.Id }
    } finally { [Threading.Monitor]::Exit($timers.SyncRoot) }

    try {
        try {
            if ($seeded) {
                _TraceServerTimerDecision -Prefix $Prefix -Timer 'autosave' -NewRule 'interval' -NewDueAt $now.AddMinutes($intervalMin) -Reason 'auto-save timer armed' -SharedState $SharedState
            } else {
                _TraceServerTimerDecision -Prefix $Prefix -Timer 'autosave' -OldRule 'interval' -OldDueAt $previousSaveAt.AddMinutes($intervalMin) -NewRule 'interval' -NewDueAt $now.AddMinutes($intervalMin) -Reason 'scheduled save attempt reserved' -SharedState $SharedState
            }
        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        if ($seeded) { return }

        $receipt.StartNotice=_WriteAutoSaveNotice $SharedState $Profile $Prefix "Scheduled auto-save is due (interval $intervalMin minutes)." -DiscordEvent autosave_started
        # A notification can retire the timer or replace the registered server.
        # Recheck after the announcement before dispatching the save.
        $current={
            [object]::ReferenceEquals($timers,$SharedState.LastAutoSave) -and $timers[$Prefix] -eq $now -and
                $null -ne $SharedState.RunningServers -and [object]::ReferenceEquals($entry,$SharedState.RunningServers[$Prefix])
        }
        if (& $current) {
            try {
                if (_ShouldSendInGameAnnouncement -Prefix $Prefix -Profile $Profile -SharedState $SharedState) {
                    [void](_SendInGameAnnouncement -Prefix $Prefix -Profile $Profile -Kind 'save')
                }
            } catch {
                _WriteAutoSaveNotice $SharedState $Profile $Prefix 'Auto-save announcement was unconfirmed.' WARN
            }
        }
        if (-not (& $current)) {
            $receipt.Request='session_changed'
            _WriteAutoSaveNotice $SharedState $Profile $Prefix 'The scheduled auto-save was skipped because its timer or registered server changed.' WARN
            return
        }
        $receipt.Request='unconfirmed'
        $ok=_ExecuteSave -Prefix $Prefix -Profile $Profile
        if ($ok -is [bool] -and $ok) {
            $receipt.Request='returned_true'
            $receipt.ResultNotice=_WriteAutoSaveNotice $SharedState $Profile $Prefix 'The auto-save request returned successfully. Disk persistence is unverified.' -DiscordEvent autosave_done
        } else {
            $receipt.Request=if ($null -eq $ok) {'no_result'} elseif ($ok -is [bool]) {'returned_false'} else {'unexpected_result'}
            _WriteAutoSaveNotice $SharedState $Profile $Prefix 'The auto-save request returned no success confirmation.' WARN
        }
    } finally {
        if ($receipt) {
            $receipt.ElapsedMs=$clock.Elapsed.TotalMilliseconds
            $receipt.FinishedUtc=[datetime]::UtcNow
            # Retain one finished receipt across profiles. Release the active
            # slot without writing back a timer the session owner removed.
            [Threading.Monitor]::Enter($timers.SyncRoot)
            try {
                $active.Remove($Prefix)
                $SharedState.LastAutoSaveOutcome=$receipt
            } finally { [Threading.Monitor]::Exit($timers.SyncRoot) }
            try {
                if (Test-EccHumanDebugEnabled $SharedState.Settings) {
                    _Log ("Auto-save attempt {0}: request={1}, start notice={2}, result notice={3}, elapsed={4:N1}ms. Notice returns do not confirm Discord delivery." -f $receipt.Id,$receipt.Request,$receipt.StartNotice,$receipt.ResultNotice,$receipt.ElapsedMs) -Level DEBUG
                }
            } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
            try {
                if (('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled) {
                    [Ecc.Diagnostics]::Note("autosave-request id=$($receipt.Id) request=$($receipt.Request) startNotice=$($receipt.StartNotice) resultNotice=$($receipt.ResultNotice)")
                }
            } catch { }
        }
    }
}

# -----------------------------------------------------------------------------
#  SCHEDULED RESTART CHECKER
#  Called every monitor tick for each running server.
#  Sends warning webhooks at 60/30/15/10/5/2/1 minutes before restart,
#  then performs a full safe shutdown + restart at the interval boundary.
#  Uses SharedState.SentWarnings (key = "PREFIX_minutes") to fire each
#  warning exactly once per session, and clears them after the restart.
# -----------------------------------------------------------------------------
function _CheckScheduledRestart {
    param([string]$Prefix, [object]$Profile, [hashtable]$SharedState)

    # Global enable gate
    $globalEnabled = $true
    if ($SharedState.Settings -and $SharedState.Settings.ContainsKey('ScheduledRestartEnabled')) {
        $globalEnabled = [bool]$SharedState.Settings.ScheduledRestartEnabled
    }
    if (-not $globalEnabled) { return }

    # Per-profile opt-out
    if ($null -ne $Profile.ScheduledRestartEnabled -and -not [bool]$Profile.ScheduledRestartEnabled) { return }

    # Must be running and have a start time
    if (-not $SharedState.RunningServers.ContainsKey($Prefix)) { return }
    $entry = $SharedState.RunningServers[$Prefix]
    if ($null -eq $entry -or $null -eq $entry.StartTime) { return }

    # Determine interval in minutes
    $intervalHours = 6.0
    if ($SharedState.Settings -and $SharedState.Settings.ContainsKey('ScheduledRestartHours')) {
        $v = 0.0
        if ([double]::TryParse("$($SharedState.Settings.ScheduledRestartHours)", [ref]$v) -and $v -gt 0) {
            $intervalHours = $v
        }
    }
    $intervalMin  = $intervalHours * 60.0

    # Ensure SentWarnings dictionary exists
    if (-not $SharedState.ContainsKey('SentWarnings')) {
        $SharedState['SentWarnings'] = [hashtable]::Synchronized(@{})
    }

    # Warning thresholds in minutes
    $warnThresholds = @(60, 30, 15, 10, 5, 2, 1)

    $playerCount = $null
    $activity = $null
    try {
        $activity = _UpdatePlayerActivityState -Prefix $Prefix -Profile $Profile -SharedState $SharedState
        if (_TestCurrentPlayerEvidence $SharedState $Prefix $activity -AllowOccupied) {$playerCount=[int]$activity.CurrentCount}
    } catch { }
    if(![object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$entry) -or
       !(_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled)){return}

    # Player polling may take time. Use the post-poll clock and only the current
    # rounded-up minute so a late tick cannot emit overlapping or expired notices.
    $uptimeMin    = ((Get-Date) - [datetime]$entry.StartTime).TotalMinutes
    $remainingMin = $intervalMin - $uptimeMin
    foreach ($thresh in $warnThresholds) {
        $warnKey = "${Prefix}_${thresh}"
        if ($remainingMin -le $thresh -and $remainingMin -gt ($thresh - 1) -and
            -not $SharedState.SentWarnings.ContainsKey($warnKey)) {

            $SharedState.SentWarnings[$warnKey] = $true
            $warningSummary = _JoinNotificationParts -Parts @(
                ("Scheduled restart in {0} minute{1}" -f $thresh, $(if ($thresh -ne 1) { 's' } else { '' })),
                $(if ($null -ne $playerCount -and $playerCount -ge 0) { "Players online: $playerCount" } else { '' })
            )
            _WriteScheduledRestartNotice $SharedState $Profile $Prefix $warningSummary -ProgramLog -Event restart_warning -Values @{
                Minutes = $thresh
                PlayerSummary = $(if ($null -ne $playerCount -and $playerCount -ge 0) { "Players online: $playerCount." } else { '' })
            }
        }
    }

    # Time to restart
    if ($remainingMin -gt 0) { return }

    $allowOccupied=$playerCount -gt 0 -and ($Profile.ScheduledRestartEnabled -eq $true -or $SharedState.Settings.ScheduledRestartEnabled -eq $true)
    if($null -eq $playerCount -or ($playerCount -gt 0 -and !$allowOccupied) -or
       !(_TestAutomaticServerOwner $SharedState $Prefix $Profile $entry) -or $entry.StopProcessIdentities){return}
    $gate=_GetServerLifecycleGate $Prefix
    if(![Threading.Monitor]::TryEnter($gate)){return}
    try{
    if($entry.ScheduledRestartInProgress -or $SharedState.PendingScheduledRestarts[$Prefix] -or
       ![object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$entry) -or
       !(_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled) -or
       !(_TestCurrentPlayerEvidence $SharedState $Prefix $activity -AllowOccupied:$allowOccupied)){return}
    $entry.ScheduledRestartInProgress=$true
    try{
    if(_TestProfileGame -Profile $Profile -KnownGame ProjectZomboid){
        if(Test-EccPzLifecyclePending $SharedState $Prefix){return}
        $request = _StartAutomaticPzRequest $SharedState $Prefix Scheduled
        if ($request -and -not $request.Accepted) {
            try { _Log "[$($Profile.GameName)] Scheduled PZ restart was not admitted: $($request.Reason)" -Level WARN }
            catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
        }
        return
    }

    if($allowOccupied){
        if(!(_InvokeInGameAnnouncementCountdown -Prefix $Prefix -Profile $Profile -Kind restart -SharedState $SharedState -ExpectedAutomaticEntry $entry)){
            _WriteScheduledRestartNotice $SharedState $Profile $Prefix 'Scheduled restart deferred because the player countdown was unconfirmed.' WARN -ProgramLog
            return
        }
    }
    $activity=_UpdatePlayerActivityState -Prefix $Prefix -Profile $Profile -SharedState $SharedState
    if(!(_TestCurrentPlayerEvidence $SharedState $Prefix $activity -AllowOccupied:$allowOccupied) -or
       !(_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled) -or
       !(_TestAutomaticServerOwner $SharedState $Prefix $Profile $entry)){return}
    $playerCountNow=[int]$activity.CurrentCount
    if(!$playerCountNow){$allowOccupied=$false}

    $restartDetail = if ($null -ne $playerCountNow -and $playerCountNow -gt 0) {
        "Scheduled restart in progress. ${playerCountNow} player(s) online; restart will proceed."
    } else {
        'Scheduled restart in progress.'
    }

    $restartStartSummary = _JoinNotificationParts -Parts @(
        'Scheduled restart beginning now',
        $(if ($null -ne $playerCountNow -and $playerCountNow -gt 0) { "Players online: $playerCountNow" } elseif ($null -ne $playerCountNow) { 'Players online: 0' } else { '' }),
        'Safe shutdown and restart in progress.'
    )
    Set-ServerRuntimeState -Prefix $Prefix -State 'restarting' -Detail $restartDetail -SharedState $SharedState
    _WriteScheduledRestartNotice $SharedState $Profile $Prefix $restartStartSummary -ProgramLog -GameLog -Event scheduled_restart_started -Values @{
        PlayerSummary = $(if ($null -ne $playerCountNow -and $playerCountNow -gt 0) { "Players online: $playerCountNow." } elseif ($null -ne $playerCountNow) { 'Players online: 0.' } else { '' })
    }

    # Clear warnings so next session starts fresh
    foreach ($thresh in $warnThresholds) {
        $warnKey = "${Prefix}_${thresh}"
        if ($SharedState.SentWarnings.ContainsKey($warnKey)) {
            $SharedState.SentWarnings.Remove($warnKey)
        }
    }

    # Clear LastAutoSave so the clock resets for the new session
    if ($SharedState.ContainsKey('LastAutoSave') -and $SharedState.LastAutoSave.ContainsKey($Prefix)) {
        $SharedState.LastAutoSave.Remove($Prefix)
    }

    if(![object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$entry) -or
       !(_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled)){return}
    $SharedState.ShutdownFlags[$Prefix] = $true
    try {
        $stopped=Invoke-SafeShutdown -Prefix $Prefix -Quiet -SkipInGameAnnouncements -ExpectedAutomaticEntry $entry -ScheduledRestart -AllowOccupied:$allowOccupied
        if($stopped -ne $true -or $SharedState.RunningServers.ContainsKey($Prefix)){return}
        Start-Sleep -Seconds 3
    } finally {
        if(!$SharedState.RunningServers[$Prefix] -or [object]::ReferenceEquals($SharedState.RunningServers[$Prefix],$entry)){
            $SharedState.ShutdownFlags[$Prefix] = $false
        }
    }
    if($SharedState.RunningServers.ContainsKey($Prefix) -or !(_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled)){return}
    $launchHandled=_StartScheduledRestartProcess $Prefix $Profile $SharedState
    if (!$launchHandled -and !$SharedState.PendingScheduledRestarts[$Prefix] -and !$SharedState.RunningServers.ContainsKey($Prefix) -and
        (_TestRestartAuthority $SharedState $Prefix $Profile $null -Scheduled)) {
        $maxAttempts = 3
        if ($null -ne $Profile.MaxRestartsPerHour) {
            try {
                $candidate = [int]$Profile.MaxRestartsPerHour
                if ($candidate -gt 0) { $maxAttempts = [Math]::Max(1, [Math]::Min($candidate, 5)) }
            } catch { }
        }

        _SchedulePendingScheduledRestart -Prefix $Prefix -Profile $Profile -SharedState $SharedState -DelaySeconds 15 -Attempt 1 -MaxAttempts $maxAttempts
    }
    }finally{$entry.Remove('ScheduledRestartInProgress')}
    }finally{[Threading.Monitor]::Exit($gate)}
}

# -----------------------------------------------------------------------------
#  AUTO-RESTART MONITOR
# -----------------------------------------------------------------------------
function Get-EccUiEventSession {
    param($SharedState,[string]$Prefix)
    $entry=$SharedState.RunningServers[$Prefix]
    if(-not $entry -or -not $entry.Pid -or -not $entry.StartTime){return ''}
    return ([string]$entry.Pid+'|'+([datetime]$entry.StartTime).ToUniversalTime().Ticks)
}
function _RecordUiGameEventAdmission {
    param([hashtable]$SharedState,[hashtable]$Receipt)
    # Called before releasing the admission lock, preserving actual producer
    # order. Only scalar accounting occurs here; no formatter, sink or REC call.
    # Closing/pre-lock failures must not introduce a new diagnostic-only wait.
    # Their counters can be unobserved when busy; these are accounted receipts,
    # not a claim that every attempted invocation was captured.
    $entered=$false
    if([Threading.Monitor]::IsEntered($SharedState.SyncRoot)){[Threading.Monitor]::Enter($SharedState.SyncRoot);$entered=$true}
    else{$entered=[Threading.Monitor]::TryEnter($SharedState.SyncRoot,0);if(-not $entered){$Receipt.Accounting='busy_unobserved';return $null}}
    try{
        if(-not $SharedState.UiGameEventAdmissionHealth){$SharedState.UiGameEventAdmissionHealth=@{Id=[guid]::NewGuid().ToString('N');Requested=0L;Admitted=0L;RefusedFull=0L;RefusedClosing=0L;FailedBeforeEnqueue=0L;UnconfirmedEnqueue=0L;RecorderFaults=0L;FullBlocked=$false;FullEpisodeActive=$false;FullReturnSeen=$false;LastFullFailureTick=0L;FailureBlocked=$false;RecorderBlocked=$false;ClosingSeen=$false;LastFullNoticeTick=0L;LastFailureNoticeTick=0L;Revision=0L;Dropped=0L;DroppedBeforeNormalAttempt=0L;Publishing=$false;Events=[Collections.Generic.List[hashtable]]::new()}}
        $Receipt.Accounting='recorded';$h=$SharedState.UiGameEventAdmissionHealth;$h.Requested++;$h.LastReceipt=$Receipt;$h.RecorderFaults+=$Receipt.RecorderFaults
        $transition='';$tick=[Diagnostics.Stopwatch]::GetTimestamp()
        switch($Receipt.Outcome){
            refused_full {$h.RefusedFull++;$h.FullBlocked=$true;$h.LastFullFailureTick=$tick;if(-not $h.FullEpisodeActive){$h.FullEpisodeActive=$true;$h.FullReturnSeen=$false;$transition='refused_full'}elseif(($tick-$h.LastFullNoticeTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='full_summary'};if($transition){$h.LastFullNoticeTick=$tick}}
            admitted {
                $h.Admitted++;$h.FullBlocked=$false
                # Brief full/free oscillation stays one aggregation episode.
                # One admitted call proves its enqueue returned, not that the
                # queue is drained. Only an observed quiet interval rearms it.
                if($h.FullEpisodeActive){if(-not $h.FullReturnSeen){$h.FullReturnSeen=$true;$transition='admission_returned_after_full'};if(($tick-$h.LastFullFailureTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$h.FullEpisodeActive=$false;$h.FullReturnSeen=$false}}
                elseif($h.FailureBlocked){$transition='admission_returned_after_failure'}
                $h.FailureBlocked=$false
            }
            refused_closing {$h.RefusedClosing++;if(-not $h.ClosingSeen){$h.ClosingSeen=$true;$transition='refused_closing'}}
            default {if($Receipt.Outcome -eq 'unconfirmed_enqueue'){$h.UnconfirmedEnqueue++}else{$h.FailedBeforeEnqueue++};if(-not $h.FailureBlocked){$h.FailureBlocked=$true;$transition='admission_failed'}elseif(($tick-$h.LastFailureNoticeTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='failure_summary'};if($transition){$h.LastFailureNoticeTick=$tick}}
        }
        if($Receipt.RecorderFaults -gt 0){if(-not $h.RecorderBlocked -and -not $transition){$transition='observer_call_failed'};$h.RecorderBlocked=$true}
        elseif($h.RecorderBlocked){$h.RecorderBlocked=$false;if(-not $transition){$transition='observer_calls_returned'}}
        $h.LastOutcome=$Receipt.Outcome
        if(-not $transition){return $null}
        $h.Revision++
        $event=@{Revision=$h.Revision;Transition=$transition;Outcome=$Receipt.Outcome;Category=$Receipt.Category;StartedUtc=$Receipt.StartedUtc;EndedUtc=$Receipt.EndedUtc;LockWaitMs=$Receipt.LockWaitMs;BodyMs=$Receipt.BodyMs;Thread=$Receipt.Thread;QueueBefore=$Receipt.QueueBefore;QueueAfter=$Receipt.QueueAfter;Requested=$h.Requested;Admitted=$h.Admitted;RefusedFull=$h.RefusedFull;RefusedClosing=$h.RefusedClosing;FailedBeforeEnqueue=$h.FailedBeforeEnqueue;UnconfirmedEnqueue=$h.UnconfirmedEnqueue;RecorderFaults=$h.RecorderFaults;LockReleased=$null;ExitObservedUtc=$null;Ready=$false;NormalAttempted=$false;NormalOutcome='NotAttempted';ConsoleReturned=$false;DebugAttempted=$false;DebugOutcome='NotAttempted';RecAttempted=$false;RecCallReturned=$false}
        $h.Events.Add($event)
        while($h.Events.Count -gt 8){if(-not $h.Events[0].NormalAttempted){$h.DroppedBeforeNormalAttempt++};$h.Events.RemoveAt(0);$h.Dropped++}
        return $event
    }finally{if($entered){[Threading.Monitor]::Exit($SharedState.SyncRoot)}}
}
function _PublishUiGameEventAdmission {
    param([hashtable]$SharedState)
    # A caller may own an outer reentrant lock. Leave bounded receipts pending
    # until a later admission boundary outside that lock; never create a worker.
    if([Threading.Monitor]::IsEntered($SharedState.SyncRoot)){return}
    $h=$null;$claimed=$false
    try{
        if(-not [Threading.Monitor]::TryEnter($SharedState.SyncRoot,0)){return}
        try{
            $h=$SharedState.UiGameEventAdmissionHealth
            if(-not $h -or $h.Publishing){return}
            $h.Publishing=$true;$claimed=$true;$pending=@()
            foreach($event in $h.Events){if(-not $event.Ready){break};$pending+=,$event}
            $dropped=$h.Dropped
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        $closing=$SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.GuiCleanupComplete -or $SharedState.ShutdownJournalDeferred
        foreach($event in $pending){
            $lockText=if($null -eq $event.LockWaitMs){'not_attempted'}else{([double]$event.LockWaitMs).ToString('F3',[Globalization.CultureInfo]::InvariantCulture)+'ms'}
            $bodyText=if($null -eq $event.BodyMs){'not_attempted'}else{([double]$event.BodyMs).ToString('F3',[Globalization.CultureInfo]::InvariantCulture)+'ms'}
            $exitText=if($null -eq $event.LockReleased){'not_attempted'}else{[string]$event.LockReleased}
            if(-not $event.NormalAttempted){
                # Each boundary attempts its normal notice once. A throwing
                # queue may have accepted it; never replay that record on polls.
                $line=switch($event.Transition){
                    refused_full {'[ERROR][UiGameEvents] Readiness/Discord event queue is full; the event was not accepted. Observed UTC='+$event.EndedUtc.ToString('o')+'. This describes that admission call; later queue state and delivery are separate.'}
                    full_summary {'[WARN][UiGameEvents] ECC still refuses readiness/Discord event admission because the queue is full; full refusals observed='+$event.RefusedFull+'. Refused events are not replayed.'}
                    admission_returned_after_full {'[INFO][UiGameEvents] ECC readiness/Discord event admission returned after earlier full-queue refusals. Only the new request was queued; earlier refusals were not replayed. Dequeue, processing, remote confirmation and visible/durable delivery remain separate.'}
                }
                try{
                    if($closing){$event.NormalOutcome='SuppressedClosing'}elseif($line){
                        $event.NormalOutcome='Unavailable'
                        try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($line);$event.NormalOutcome='Queued'}}catch{$event.NormalOutcome='Unconfirmed'}
                        if($event.NormalOutcome -ne 'Queued'){try{Write-Host $line -ForegroundColor Yellow;$event.ConsoleReturned=$true}catch{}}
                    }else{$event.NormalOutcome='NotRequired'}
                }finally{$event.NormalAttempted=$true}
            }
            if(-not $closing -and -not $event.DebugAttempted -and (Test-EccHumanDebugEnabled $SharedState.Settings)){
                $line='[DEBUG][UiGameEvents] ECC evaluated readiness/Discord event admission on caller thread={0}; retained boundary={1}, outcome={2}, category={3}. Started UTC={4:o}, body ended UTC={5:o}; shared-state lock wait={6}, functional admission body={7}; queue snapshots before/after={8}/{9}, capacity=64. Calls accounted={10}, enqueue returned={11}, full/closing refusals={12}/{13}, failed before enqueue={14}, uncertain enqueue={15}, wait/profile recorder-call faults={16}. Admission lock exit returned={17}; publication thread={18}, normal notice={19}; owner={20}, revision={21}, older receipts evicted={22}. Request/lock entry, enqueue return, dequeue, processing and remote/visible/durable delivery are distinct. Event-queue residence, UI application/layout, observer cost and native release are not measured; retained chronology describes the earlier call. Closing/pre-lock receipts may be unobserved when accounting is busy.' -f $event.Thread,$event.Transition,$event.Outcome,$event.Category,$event.StartedUtc,$event.EndedUtc,$lockText,$bodyText,$event.QueueBefore,$event.QueueAfter,$event.Requested,$event.Admitted,$event.RefusedFull,$event.RefusedClosing,$event.FailedBeforeEnqueue,$event.UnconfirmedEnqueue,$event.RecorderFaults,$exitText,[Threading.Thread]::CurrentThread.ManagedThreadId,$event.NormalOutcome,$h.Id,$event.Revision,$dropped
                try{$event.DebugOutcome='Unavailable';if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($line);$event.DebugOutcome='Queued'}}catch{$event.DebugOutcome='Unconfirmed'}finally{$event.DebugAttempted=$true}
            }
            # Separate eligibility/attempt flags retain off/on independence and
            # original chronology. A returned marker is not durable recording.
            if(-not $event.RecAttempted -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
                try{[Ecc.Diagnostics]::Note(('ui-event-admission owner={0} revision={1} transition={2} outcome={3} category={4} startedUtc={5:o} endedUtc={6:o} lockWait={7} body={8} thread={9} requested={10} admitted={11} full={12} closing={13} failedBeforeEnqueue={14} unconfirmedEnqueue={15} recorderFaults={16} lockExitReturned={17} notice={18} evicted={19} exitObservedUtc={20:o}' -f $h.Id,$event.Revision,$event.Transition,$event.Outcome,$event.Category,$event.StartedUtc,$event.EndedUtc,$lockText,$bodyText,$event.Thread,$event.Requested,$event.Admitted,$event.RefusedFull,$event.RefusedClosing,$event.FailedBeforeEnqueue,$event.UnconfirmedEnqueue,$event.RecorderFaults,$exitText,$event.NormalOutcome,$dropped,$event.ExitObservedUtc));$event.RecCallReturned=$true}catch{}finally{$event.RecAttempted=$true}
            }
        }
    }catch{}finally{
        if($claimed){[Threading.Monitor]::Enter($SharedState.SyncRoot);try{$h.Publishing=$false}finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}}
    }
}
function Add-EccUiGameEvent {
    param([hashtable]$SharedState,[string]$Prefix,[ValidateSet('Ready','Response','Game')][string]$Kind='Ready',[string]$Event='joinable',[string]$Signal='',[hashtable]$Values,[string]$SourcePath='')
    $waitSpan=$null;$locked=$false;$bodyTick=0L;$primary=$null;$record=$null
    $r=@{StartedUtc=[datetime]::UtcNow;EndedUtc=[datetime]::MinValue;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Outcome='failed_before_enqueue';Category='none';LockWaitMs=$null;BodyMs=$null;QueueBefore=$null;QueueAfter=$null;EnqueueAttempted=$false;LockReleased=$null;RecorderFaults=0L}
    # The outer finally owns any acquired lock even if optional wait-span
    # finalization fails. Only the existing functional body can admit an event.
    try{
        try{$waitSpan=[Ecc.Diagnostics]::Begin('event:admission-wait', 'ServerManager.psm1:Add-EccUiGameEvent', $null)}catch{$r.RecorderFaults++}
        try{
            try{[Ecc.Diagnostics]::Profile($Prefix)}catch{$r.RecorderFaults++}
            if($SharedState.AppClosing -or $SharedState.StopMonitor){$r.Outcome='refused_closing';return $false}
            $at=[Diagnostics.Stopwatch]::GetTimestamp()
            try{[Threading.Monitor]::Enter($SharedState.SyncRoot);$locked=$true}finally{$r.LockWaitMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        }finally{try{[Ecc.Diagnostics]::End($waitSpan)}catch{$r.RecorderFaults++}}
        $bodyTick=[Diagnostics.Stopwatch]::GetTimestamp()
        if(-not $SharedState.ContainsKey('UiGameEvents')){$SharedState.UiGameEvents=[Collections.Concurrent.ConcurrentQueue[object]]::new()}
        $r.QueueBefore=$SharedState.UiGameEvents.Count
        if($SharedState.UiGameEvents.Count -ge 64){
            $SharedState.UiGameEventError='Readiness/Discord event queue is full; the event was not accepted.'
            $r.Outcome='refused_full'
            return $false
        }
        $key=$Prefix.ToUpperInvariant();$copied=@{};if($Values){foreach($name in $Values.Keys){$copied[$name]=$Values[$name]}}
        $source=if($SharedState.GameLogSources){$SharedState.GameLogSources[$key]}else{$null}
        $pending=@{Prefix=$key;Kind=$Kind;Event=$Event;Signal=$Signal;Values=$copied;Session=(Get-EccUiEventSession $SharedState $key);SourceIdentity=[string]$source.Identity;SourcePath=$SourcePath}
        $r.EnqueueAttempted=$true;$SharedState.UiGameEvents.Enqueue($pending);$r.Outcome='admitted'
        return $true
    }catch{
        $primary=$_;$r.Outcome=if($r.EnqueueAttempted){'unconfirmed_enqueue'}else{'failed_before_enqueue'}
        try{$cause=$_.Exception.GetBaseException();$r.Category=if($cause -is [OperationCanceledException]){'cancelled'}elseif($cause -is [UnauthorizedAccessException]){'access_denied'}elseif($cause -is [IO.IOException]){'io'}elseif($cause -is [InvalidOperationException]){'invalid_operation'}else{'other'}}catch{$r.Category='other'}
        throw
    }finally{
        if($bodyTick){$r.BodyMs=([Diagnostics.Stopwatch]::GetTimestamp()-$bodyTick)*1000.0/[Diagnostics.Stopwatch]::Frequency}
        $r.EndedUtc=[datetime]::UtcNow;try{if($locked){$r.QueueAfter=$SharedState.UiGameEvents.Count}}catch{}
        try{$record=_RecordUiGameEventAdmission $SharedState $r}catch{}
        try{
            if($locked){[Threading.Monitor]::Exit($SharedState.SyncRoot);$locked=$false;$r.LockReleased=$true}
        }catch{
            $r.LockReleased=$false
            # Keep a functional cause when cleanup also fails. Private exception
            # data is never serialized by the scalar admission publisher.
            if($primary){try{$primary.Exception.Data['ECC.UiEventAdmissionCleanupFailure']=$_.Exception}catch{}}else{throw}
        }finally{
            # Ready means this receipt is finalized, not that exit returned.
            # A later safe boundary may publish an unconfirmed exit without
            # claiming release or permanently blocking the bounded history.
            if($record){$record.LockReleased=$r.LockReleased;$record.ExitObservedUtc=[datetime]::UtcNow;$record.Ready=$true}
            if(-not $locked){try{_PublishUiGameEventAdmission $SharedState}catch{}}
        }
    }
}
function _GetUiGameEventConsumerOwner {
    param([hashtable]$SharedState)
    # The existing monitor is the consumer. Keep only one module-local binding;
    # its weak state reference cannot retain an old UI/profile graph after rebind.
    # Private row keys/signatures are never part of the exported scalar health.
    $owner=$script:_UiGameEventConsumerOwner;$thread=[Threading.Thread]::CurrentThread.ManagedThreadId
    if(-not $owner -or -not [object]::ReferenceEquals($owner.State.Target,$SharedState) -or $owner.Thread -ne $thread){
        if($owner){$owner.Health.BindingCurrent=$false;$owner.Health.BlockedOwners=0;foreach($row in $owner.Rows.Values){$row.Health.Active=$false;$row.Health.RetirementReason='consumer_rebound';$row.Health.RetiredUtc=[datetime]::UtcNow};$owner.Rows.Clear()}
        $h=@{Id=[guid]::NewGuid().ToString('N');BindingCurrent=$true;Thread=$thread;Dequeued=0L;HandlersReturned=0L;Failed=0L;Skipped=0L;RuntimeCallsReturned=0L;DispatchCallsReturned=0L;ReadyDispatchAccepted=0L;ReadyDispatchDeclined=0L;StampsWritten=0L;RetainedEpisodeOwners=0L;Outcomes=@{};LastRefusalTick=0L;Revision=0L;Dropped=0L;Events=[Collections.Generic.List[hashtable]]::new()}
        $owner=@{State=[WeakReference]::new($SharedState);Thread=$thread;Health=$h;Rows=@{}};$script:_UiGameEventConsumerOwner=$owner;$SharedState.UiGameEventConsumptionHealth=$h
    }
    $owner.Health.BlockedOwners=0
    foreach($key in @($owner.Rows.Keys)){
        $row=$owner.Rows[$key];$reason=''
        if($null -ne $SharedState.Profiles -and -not $SharedState.Profiles.ContainsKey($key)){$reason='profile_removed'}
        else{$identity=_GetMonitorFailureIdentity $SharedState $key;if($identity.Kind -ne 'unknown' -and $row.Signature -ne $identity.Signature){$reason='context_changed'}}
        if($reason){$row.Health.Active=$false;$row.Health.RetirementReason=$reason;$row.Health.RetiredUtc=[datetime]::UtcNow;$owner.Rows.Remove($key)}elseif($row.Health.Blocked){$owner.Health.BlockedOwners++}
    }
    $owner.Health.RetainedEpisodeOwners=$owner.Rows.Count
    return $owner
}
function _ObserveUiGameEventConsumption {
    param([hashtable]$SharedState,[hashtable]$Owner,[hashtable]$Receipt,[string]$Prefix,[hashtable]$BeforeIdentity,$Failure,[string]$OriginalNotice)
    $event=$null;$h=$null
    try{
        $h=$Owner.Health;$h.Dequeued++;$h.LastReceipt=$Receipt
        if(-not $h.Outcomes.ContainsKey($Receipt.Outcome)){$h.Outcomes[$Receipt.Outcome]=0L};$h.Outcomes[$Receipt.Outcome]++
        if($Receipt.RuntimeReturned){$h.RuntimeCallsReturned++};if($Receipt.DispatchReturned){$h.DispatchCallsReturned++};if($Receipt.DispatchAccepted -eq $true){$h.ReadyDispatchAccepted++}elseif($Receipt.DispatchAccepted -eq $false){$h.ReadyDispatchDeclined++};if($Receipt.StampWritten){$h.StampsWritten++}
        $row=if($Prefix){$Owner.Rows[$Prefix]}else{$null}
        # Healthy entries without a pending episode need no extra identity
        # lookup. Existing guards already captured/verified their cached session.
        $after=if($row -or $Failure){_GetMonitorFailureIdentity $SharedState $Prefix}else{$BeforeIdentity}
        if($row -and $BeforeIdentity.Kind -ne 'unknown' -and $row.Signature -ne $BeforeIdentity.Signature){$row.Health.Active=$false;$row.Health.RetirementReason='context_changed';$row.Health.RetiredUtc=[datetime]::UtcNow;$Owner.Rows.Remove($Prefix);$row=$null}
        $unverified=$BeforeIdentity.Kind -eq 'unknown' -or $after.Kind -eq 'unknown';$changed=-not $unverified -and $BeforeIdentity.Signature -ne $after.Signature
        $transition='';$episode=$null;$tick=[Diagnostics.Stopwatch]::GetTimestamp()
        if($Failure){
            $h.Failed++
            if(-not $row){$episode=@{Id=[guid]::NewGuid().ToString('N');EpisodeId='';Active=$true;RetirementReason='';RetiredUtc=$null;Blocked=$false;Failures=0L;EpisodeFailures=0L;Cancellations=0L;ReturnsAfterFailure=0L;LastNoticeTick=0L;UnverifiedNotice=$false};$row=@{Signature=$BeforeIdentity.Signature;Health=$episode};if($Prefix){$Owner.Rows[$Prefix]=$row}}else{$episode=$row.Health}
            if(-not $episode.Blocked){$episode.Blocked=$true;$episode.UnverifiedNotice=$false;$episode.EpisodeId=[guid]::NewGuid().ToString('N');$episode.EpisodeFailures=0L;$transition='failed'}elseif(($tick-$episode.LastNoticeTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='failure_summary'}
            $episode.Failures++;$episode.EpisodeFailures++;if($Receipt.Category -eq 'cancelled'){$episode.Cancellations++}
        }elseif($Receipt.HandlerReturned){
            $h.HandlersReturned++
            if($row -and $row.Health.Blocked -and -not $changed){$episode=$row.Health;if($unverified){if(-not $episode.UnverifiedNotice){$episode.UnverifiedNotice=$true;$transition='returned_owner_unverified'}}else{$episode.Blocked=$false;$episode.ReturnsAfterFailure++;$transition='handler_returned_after_failure'}}
        }else{
            $h.Skipped++
            # Intentional stale/duplicate/runtime/auth refusals are not failures
            # or recovery. Summarize them without per-item normal chatter.
            if($h.Skipped -eq 1 -or ($tick-$h.LastRefusalTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='refusals_observed';$h.LastRefusalTick=$tick}
        }
        if($row -and $changed){$row.Health.Active=$false;$row.Health.RetirementReason='context_changed_during_item';$row.Health.RetiredUtc=[datetime]::UtcNow;if($Prefix){$Owner.Rows.Remove($Prefix)}}
        $h.RetainedEpisodeOwners=$Owner.Rows.Count
        if($transition -or $changed){
            $h.BlockedOwners=0
            foreach($pending in $Owner.Rows.Values){if($pending.Health.Blocked){$h.BlockedOwners++}}
        }
        if(-not $transition){return}
        if($episode){$episode.LastNoticeTick=$tick}
        $h.Revision++;$event=$Receipt.Clone();$event.Revision=$h.Revision;$event.Transition=$transition;$event.Episode=if($episode){$episode.EpisodeId}else{''};$event.Dequeued=$h.Dequeued;$event.Failed=$h.Failed;$event.HandlersReturned=$h.HandlersReturned;$event.Skipped=$h.Skipped;$event.NormalOutcome='NotRequired';$event.DebugOutcome='NotAttempted';$event.RecCallReturned=$false
        $h.Events.Add($event);while($h.Events.Count -gt 8){$h.Events.RemoveAt(0);$h.Dropped++}
        $closing=$SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.GuiCleanupComplete -or $SharedState.ShutdownJournalDeferred
        $normal=switch($transition){
            failed {'[ERROR][UiGameEvents] '+$OriginalNotice}
            failure_summary {'[WARN][UiGameEvents] ECC still encounters event-handler failures on this owner/session; failures observed='+$episode.Failures+'. Earlier runtime/dispatch effects can remain. Dequeued events are not replayed.'}
            handler_returned_after_failure {'[INFO][UiGameEvents] ECC later event handler returned after an earlier failure on the same cached owner/session. Dispatch may have declined; runtime state, remote confirmation, visible delivery and earlier effects remain separate.'}
            returned_owner_unverified {'[WARN][UiGameEvents] ECC event handler returned, but cached session identity is unavailable. Earlier failure ownership remains unreconciled; no remote delivery or session recovery is confirmed.'}
        }
        if($closing){$event.NormalOutcome='SuppressedClosing'}elseif($normal){
            $event.NormalOutcome='Unavailable';try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($normal);$event.NormalOutcome='Queued'}}catch{$event.NormalOutcome='Unconfirmed'}
            if($event.NormalOutcome -ne 'Queued'){try{Write-Host ('[WARN][UiGameEvents] ECC could not admit its event-consumer notice to Program Log. Handler outcome='+$Receipt.Outcome+', phase='+$Receipt.Phase+', category='+$Receipt.Category+'. Earlier effects remain; dequeued events are not replayed.') -ForegroundColor Yellow}catch{}}
        }
        if(-not $closing -and (Test-EccHumanDebugEnabled $SharedState.Settings)){
            $handlerText=if($null -eq $Receipt.HandlerMs){'not_attempted'}else{([double]$Receipt.HandlerMs).ToString('F3',[Globalization.CultureInfo]::InvariantCulture)+'ms'}
            $reason=switch($Receipt.Outcome){
                rejected_profile_or_session {'the profile is absent or the queued process session no longer matches'}
                rejected_source {'the queued log-source identity differs from the current source'}
                rejected_path {'the queued path is outside the current source file set'}
                rejected_status_or_session {'status is not running or the session changed during verification'}
                rejected_identity {'the cached tracked process identity could not be confirmed alive'}
                rejected_runtime {'runtime state forbids readiness or announcement processing'}
                rejected_auth {'Hytale authentication/joinability has not passed its existing gate'}
                duplicate_ready {'the existing readiness-notification stamp already covers this profile'}
                stopped_after_status {'shutdown/monitor stop was observed after the status call'}
                unrecognized_kind {'no supported readiness, response or game-event handler matched'}
                failed {'the event handler or verification call threw; earlier effects may remain'}
                default {'the guarded handler call returned; downstream delivery and state verification remain separate'}
            }
            $detail='[DEBUG][UiGameEvents] ECC consumed a queued readiness/Discord event on its existing consumer thread={0}; boundary={1}, kind={2}, outcome={3}, phase={4}, category={5}. Started UTC={6:o}, ended UTC={7:o}; dequeue call={8:N3}ms, verification={9:N3}ms, handler={10}, total processing={11:N3}ms. Runtime call returned={12}, dispatch attempted/returned={13}/{14}, ready dispatch reported acceptance={15}, notification stamp written={16}; no escaping handler error={17}. Owner={18}, revision={19}, dequeued={20}, handler returns={21}, failures={22}, refusals/duplicates={23}, remaining snapshot={24}, normal notice admission={25}, older snapshots evicted={26}. Dequeue is not delivery; call return is not verified state application, HTTP/game acknowledgement or remote visibility. Earlier partial effects remain and no item is replayed. Queue residence, UI/layout, cleanup and observer cost are unmeasured.' -f $Receipt.Thread,$transition,$Receipt.Kind,$Receipt.Outcome,$Receipt.Phase,$Receipt.Category,$Receipt.StartedUtc,$Receipt.EndedUtc,$Receipt.DequeueMs,$Receipt.VerificationMs,$handlerText,$Receipt.TotalMs,$Receipt.RuntimeReturned,$Receipt.DispatchAttempted,$Receipt.DispatchReturned,$Receipt.DispatchAccepted,$Receipt.StampWritten,$Receipt.HandlerReturned,$h.Id,$event.Revision,$h.Dequeued,$h.HandlersReturned,$h.Failed,$h.Skipped,$Receipt.Remaining,$event.NormalOutcome,$h.Dropped
            $detail+=' ECC chose this outcome because '+$reason+'.'
            if($transition -eq 'returned_owner_unverified'){$detail+=' Cached process identity is unavailable; the earlier failure remains unreconciled.'}
            $event.DebugOutcome='Unavailable';try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue($detail);$event.DebugOutcome='Queued'}}catch{$event.DebugOutcome='Unconfirmed'}
            if($event.DebugOutcome -ne 'Queued'){try{Write-Host $detail -ForegroundColor Gray}catch{}}
        }
    }catch{} # Observe only: committed state/output and original cause survive.
    try{if($event -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
        $handlerText=if($null -eq $Receipt.HandlerMs){'not_attempted'}else{([double]$Receipt.HandlerMs).ToString('F3',[Globalization.CultureInfo]::InvariantCulture)}
        [Ecc.Diagnostics]::Note(('ui-event-consumption owner={0} revision={1} episode={2} transition={3} kind={4} outcome={5} phase={6} category={7} startedUtc={8:o} endedUtc={9:o} processingMs={10} handlerMs={11} thread={12} dequeued={13} failed={14} returned={15} skipped={16} remaining={17} runtimeCallReturned={18} dispatchReturned={19} readyDispatchReportedAcceptance={20} stampWritten={21} evicted={22}' -f $h.Id,$event.Revision,$event.Episode,$event.Transition,$Receipt.Kind,$Receipt.Outcome,$Receipt.Phase,$Receipt.Category,$Receipt.StartedUtc,$Receipt.EndedUtc,$Receipt.TotalMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$handlerText,$Receipt.Thread,$h.Dequeued,$h.Failed,$h.HandlersReturned,$h.Skipped,$Receipt.Remaining,$Receipt.RuntimeReturned,$Receipt.DispatchReturned,$Receipt.DispatchAccepted,$Receipt.StampWritten,$h.Dropped));$event.RecCallReturned=$true
    }}catch{}
}
function Invoke-EccUiGameEvents {
    param([hashtable]$SharedState)
    if(-not $SharedState.UiGameEvents -or $SharedState.AppClosing -or $SharedState.StopMonitor){return}
    Initialize-ServerManager -SharedState $SharedState
    $consumerOwner=$null;try{$consumerOwner=_GetUiGameEventConsumerOwner $SharedState}catch{}
    for($i=0;$i -lt 8;$i++){
        if($SharedState.AppClosing -or $SharedState.StopMonitor){return}
        $dequeueTick=[Diagnostics.Stopwatch]::GetTimestamp();$item=$null;if(-not $SharedState.UiGameEvents.TryDequeue([ref]$item)){return};$dequeueEndedTick=[Diagnostics.Stopwatch]::GetTimestamp()
        $r=@{StartedUtc=[datetime]::MinValue;EndedUtc=[datetime]::MinValue;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Kind='other';Outcome='unrecognized_kind';Phase='profile_session';Category='none';RuntimeReturned=$false;DispatchAttempted=$false;DispatchReturned=$false;DispatchAccepted=$null;StampWritten=$false;HandlerReturned=$false;DequeueMs=($dequeueEndedTick-$dequeueTick)*1000.0/[Diagnostics.Stopwatch]::Frequency;VerificationMs=0.0;HandlerMs=$null;TotalMs=0.0;Remaining=$null}
        $handlerTick=0L;$failure=$null;$notice='';$key='';$identity=@{Signature='';Kind='unknown'};$r.StartedUtc=[datetime]::UtcNow;$itemTick=[Diagnostics.Stopwatch]::GetTimestamp()
        try{
            $key=$item.Prefix;$profile=$SharedState.Profiles[$key]
            # Reuse the existing guard's cache read for observation; do not add
            # a process query or alter its short-circuit/revalidation policy.
            if(-not $profile -or -not $item.Session -or $item.Session -ne ($verifiedSession=(Get-EccUiEventSession $SharedState $key))){$r.Outcome='rejected_profile_or_session';continue}
            try{
                $separator=$verifiedSession.IndexOf('|');$observedProcessId=0L;$observedStartTicks=0L
                $known=[long]::TryParse($verifiedSession.Substring(0,$separator),[ref]$observedProcessId) -and $observedProcessId -gt 0 -and [long]::TryParse($verifiedSession.Substring($separator+1),[ref]$observedStartTicks) -and $observedStartTicks -gt 0
                $identity=@{Signature=$verifiedSession;Kind=$(if($known){'cached'}else{'unknown'})}
            }catch{} # Metadata uncertainty cannot change the original guard.
            $source=if($SharedState.GameLogSources){$SharedState.GameLogSources[$key]}else{$null}
            $r.Phase='source_identity';if($item.SourceIdentity -and $item.SourceIdentity -ne [string]$source.Identity){$r.Outcome='rejected_source';continue}
            $r.Phase='source_path';if($item.SourcePath -and $source -and $source.Files -notcontains $item.SourcePath){$r.Outcome='rejected_path';continue}
            $SharedState.UiGameEventStage='Verifying '+$item.Kind+' event for '+$key
            # Inspect diagnostic kind only after the original source/session
            # guards; stale payloads need no extra property access or formatting.
            try{if($item.Kind -in @('Ready','Response','Game')){$r.Kind=[string]$item.Kind}}catch{}
            $r.Phase='status';$status=Get-ServerStatus -Prefix $key
            if($SharedState.AppClosing -or $SharedState.StopMonitor){$r.Outcome='stopped_after_status';return}
            if($status.RunningKnown -eq $false -or -not $status.Running -or $item.Session -ne (Get-EccUiEventSession $SharedState $key)){$r.Outcome='rejected_status_or_session';continue}
            $tracked=$SharedState.RunningServers[$key]
            $r.Phase='native_identity';if(-not (_TestProcessIdentityAlive @{Pid=$tracked.Pid;StartedUtc=([datetime]$tracked.StartTime).ToUniversalTime().Ticks})){$r.Outcome='rejected_identity';continue}
            $r.Phase='runtime_state';$runtime=Get-ServerRuntimeState -Prefix $key -SharedState $SharedState
            if(([string]$runtime.Code).ToLowerInvariant() -in @('stopping','stopped','idle_shutdown','failed','blocked','startup_failed')){$r.Outcome='rejected_runtime';continue}
            $r.Phase='destination'
            if(-not $SharedState.WebhookQueue){throw 'Discord webhook queue is unavailable.'}
            switch($item.Kind){
                Ready {
                    $r.Phase='hytale_gate';if($profile.KnownGame -eq 'Hytale' -and -not (Test-EccHytaleJoinable $SharedState $key)){$r.Outcome='rejected_auth';continue}
                    if($profile.KnownGame -eq 'Palworld' -and !(_TestPalworldRosterReady $SharedState $key)){$r.Outcome='rejected_auth';continue}
                    if(-not $SharedState.ServerStartNotified){$SharedState.ServerStartNotified=[hashtable]::Synchronized(@{})}
                    $r.Phase='duplicate';if($SharedState.ServerStartNotified.ContainsKey($key)){$r.Outcome='duplicate_ready';continue}
                    $handlerTick=[Diagnostics.Stopwatch]::GetTimestamp();$r.Phase='runtime_promotion'
                    # Runtime-call return, dispatch return and duplicate stamp
                    # are independent. A later throw cannot roll back the first.
                    Set-JoinableServerRuntimeState -Prefix $key -Force -SharedState $SharedState -EvidenceSource game_signal
                    $r.RuntimeReturned=$true;$r.Phase='ready_dispatch';$r.DispatchAttempted=$true
                    $readyValues=if(_TestProfileGame -Profile $profile -KnownGame 'Palworld'){@{ReadinessKind='game_signal'}}else{$null}
                    $sendResult=Send-DiscordGameEvent -Profile $profile -Prefix $key -Event joinable -Tag JOINABLE -SharedState $SharedState -Values $readyValues
                    $r.DispatchReturned=$true;$r.DispatchAccepted=[bool]$sendResult
                    if($sendResult){$SharedState.ServerStartNotified[$key]=$true;$r.StampWritten=$true}
                    $r.HandlerReturned=$true;$r.Outcome='ready_handler_returned'
                }
                Response {$handlerTick=[Diagnostics.Stopwatch]::GetTimestamp();$r.Phase='response';_MaybePromoteJoinableFromCommandResponse -Prefix $key -Signal $item.Signal -SharedState $SharedState;$r.HandlerReturned=$true;$r.Outcome='response_handler_returned'}
                Game {$handlerTick=[Diagnostics.Stopwatch]::GetTimestamp();$r.Phase='game_dispatch';$r.DispatchAttempted=$true;Send-DiscordGameEvent -Profile $profile -Prefix $key -Event $item.Event -Values $item.Values -SharedState $SharedState|Out-Null;$r.DispatchReturned=$true;$r.HandlerReturned=$true;$r.Outcome='game_handler_returned'}
            }
        }catch{
            $failure=$_;$r.Outcome='failed'
            try{$cause=$_.Exception.GetBaseException();$r.Category=if($cause -is [OperationCanceledException]){'cancelled'}elseif($cause -is [UnauthorizedAccessException]){'access_denied'}elseif($cause -is [IO.IOException]){'io'}elseif($cause -is [InvalidOperationException]){'invalid_operation'}else{'other'}}catch{$r.Category='other'}
            $SharedState.UiGameEventError='Event '+$item.Kind+' for '+$item.Prefix+' failed: '+$failure.Exception.Message
            $notice=$SharedState.UiGameEventError
        }finally{
            $endedTick=[Diagnostics.Stopwatch]::GetTimestamp();$r.EndedUtc=[datetime]::UtcNow;$r.TotalMs=($endedTick-$itemTick)*1000.0/[Diagnostics.Stopwatch]::Frequency
            if($handlerTick){$r.VerificationMs=($handlerTick-$itemTick)*1000.0/[Diagnostics.Stopwatch]::Frequency;$r.HandlerMs=($endedTick-$handlerTick)*1000.0/[Diagnostics.Stopwatch]::Frequency}else{$r.VerificationMs=$r.TotalMs}
            try{$r.Remaining=$SharedState.UiGameEvents.Count}catch{}
            # The item is already removed. Diagnostics cannot requeue it,
            # undo earlier state/dispatch effects or turn log failure into retry.
            try{
                if($consumerOwner){[void](_ObserveUiGameEventConsumption $SharedState $consumerOwner $r $key $identity $failure $notice)}
                elseif($failure -and -not ($SharedState.AppClosing -or $SharedState.StopMonitor -or $SharedState.GuiCleanupComplete -or $SharedState.ShutdownJournalDeferred)){
                    # If the optional observer could not initialize, preserve the
                    # old per-error route with an independent safe sink fence.
                    # Counts/episode dedup are unavailable on this fallback path.
                    try{if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[ERROR][UiGameEvents] '+$notice)}}catch{}
                }
            }catch{}
        }
    }
}
function _NewMonitorFailureOwner {
    # Private owner-thread index; only each row's scalar Health may be exposed.
    # Prefix/cached identity stay here, never in new human or REC metadata.
    return @{Id=[guid]::NewGuid().ToString('N');Rows=@{}}
}
function _GetMonitorFailureIdentity {
    param([hashtable]$SharedState,[string]$Prefix)
    try{
        $run=$SharedState.RunningServers[$Prefix]
        if(-not $run){return @{Signature='not_tracked';Kind='untracked'}}
        $processId=0L
        if(-not [long]::TryParse([string]$run.Pid,[ref]$processId) -or $processId -le 0 -or -not $run.StartTime){return @{Signature='';Kind='unknown'}}
        $started=[datetime]$run.StartTime
        if($started -eq [datetime]::MinValue){return @{Signature='';Kind='unknown'}}
        return @{Signature=([string]$processId+'|'+$started.ToUniversalTime().Ticks);Kind='tracked'}
    }catch{return @{Signature='';Kind='unknown'}}
}
function _RetireMonitorFailureRows {
    param([hashtable]$SharedState,[hashtable]$Owner,[switch]$All)
    # Cached facts only: no process/source probe or lifecycle decision. Removing
    # observation ownership is not server recovery or native resource release.
    try{
    if(-not $All -and $null -eq $SharedState.Profiles){return}
    foreach($key in @($Owner.Rows.Keys)){
        $row=$Owner.Rows[$key];$reason=''
        if($All){$reason='owner_cleanup'}
        elseif(-not $SharedState.Profiles.ContainsKey($key)){$reason='profile_removed'}
        else{
            $current=_GetMonitorFailureIdentity $SharedState $key
            # Missing identity is uncertainty, not evidence that the retained
            # session changed. A later known identity can reconcile this row.
            if($current.Kind -ne 'unknown' -and $row.Signature -ne $current.Signature){$reason=if($row.Signature -eq ''){'context_resolved'}else{'context_changed'}}
        }
        if($reason){$row.Health.Active=$false;$row.Health.RetirementReason=$reason;$row.Health.RetiredUtc=[datetime]::UtcNow;$Owner.Rows.Remove($key)}
    }
    }catch{} # Optional pruning cannot abort monitoring or claim missing release.
}
function _ObserveMonitorProfileOutcome {
    param([hashtable]$SharedState,[hashtable]$Owner,[string]$Prefix,[hashtable]$BeforeIdentity,
        $Failure,[string]$NormalMessage,[string]$Decision,[datetime]$StartedUtc,[datetime]$EndedUtc,[double]$ExecutionMs)
    $event=$null;$h=$null
    try{
        $row=$Owner.Rows[$Prefix]
        if($row -and $BeforeIdentity.Kind -ne 'unknown' -and $row.Signature -ne $BeforeIdentity.Signature){$row.Health.Active=$false;$row.Health.RetirementReason=if($row.Signature -eq ''){'context_resolved'}else{'context_changed'};$row.Health.RetiredUtc=[datetime]::UtcNow;$Owner.Rows.Remove($Prefix);$row=$null}
        if(-not $row -and -not $Failure){return}
        if(-not $row){
            $h=@{Id=[guid]::NewGuid().ToString('N');OwnerId=$Owner.Id;Episode='';OwnerEvidence=$BeforeIdentity.Kind;Active=$true;RetirementReason='';RetiredUtc=$null;Blocked=$false;Failures=0L;EpisodeFailures=0L;Cancellations=0L;ReturnsAfterFailure=0L;UnverifiedReturns=0L;UnverifiedNotice=$false;LastNoticeTick=0L;Revision=0L;Dropped=0L;Events=[Collections.Generic.List[hashtable]]::new()}
            $row=@{Signature=$BeforeIdentity.Signature;Health=$h};$Owner.Rows[$Prefix]=$row
        }else{$h=$row.Health}
        # A profile visit can itself change/remove its process owner. Retire the
        # earlier context rather than attach its error/return to a new session.
        $afterIdentity=_GetMonitorFailureIdentity $SharedState $Prefix
        $unverified=$BeforeIdentity.Kind -eq 'unknown' -or $afterIdentity.Kind -eq 'unknown'
        $changed=-not $unverified -and $BeforeIdentity.Signature -ne $afterIdentity.Signature
        $h.OwnerEvidence=if($unverified){'unknown'}else{$BeforeIdentity.Kind}
        if($changed){$h.Active=$false;$h.RetirementReason='context_changed_during_visit';$h.RetiredUtc=[datetime]::UtcNow;$Owner.Rows.Remove($Prefix)}
        $kind='none';$transition='';$tick=[Diagnostics.Stopwatch]::GetTimestamp()
        if($Failure){
            try{$cause=$Failure.Exception.GetBaseException();$kind=if($cause -is [OperationCanceledException]){'cancelled'}elseif($cause -is [UnauthorizedAccessException]){'access_denied'}elseif($cause -is [IO.IOException]){'io'}elseif($cause -is [InvalidOperationException]){'invalid_operation'}else{'other'}}catch{$kind='other'}
            if(-not $h.Blocked){$h.Blocked=$true;$h.Episode=[guid]::NewGuid().ToString('N');$h.EpisodeFailures=0L;$h.UnverifiedNotice=$false;$transition='failed'}
            elseif(($tick-$h.LastNoticeTick)/[Diagnostics.Stopwatch]::Frequency -ge 30){$transition='summary'}
            $h.Failures++;$h.EpisodeFailures++;if($kind -eq 'cancelled'){$h.Cancellations++}
        }elseif(-not $changed -and $h.Blocked){
            if($unverified){$h.UnverifiedReturns++;if(-not $h.UnverifiedNotice){$h.UnverifiedNotice=$true;$transition='returned_owner_unverified'}}
            else{$h.Blocked=$false;$h.ReturnsAfterFailure++;$transition='returned_after_failure'}
        }
        $h.LastObservedUtc=[datetime]::UtcNow;$h.LastCategory=$kind;$SharedState.LastMonitorFailureEpisode=$h
        if(-not $transition){return}
        $h.LastNoticeTick=$tick;$h.Revision++
        $decisionSafe=if($Decision -in @('checked','owned-pz-lifecycle','owned-failed-launch','startup-handled','idle-handled','scheduled-restart-handled','auto-restart-disabled','failed')){$Decision}else{'other'}
        $event=@{Revision=$h.Revision;Episode=$h.Episode;Transition=$transition;Category=$kind;Decision=$decisionSafe;OwnerEvidence=$h.OwnerEvidence;Active=$h.Active;StartedUtc=$StartedUtc;EndedUtc=$EndedUtc;ObservedUtc=$h.LastObservedUtc;ExecutionMs=[Math]::Max(0,$ExecutionMs);Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Failures=$h.Failures;EpisodeFailures=$h.EpisodeFailures;Cancellations=$h.Cancellations;ReturnsAfterFailure=$h.ReturnsAfterFailure;UnverifiedReturns=$h.UnverifiedReturns;NormalOutcome='Unconfirmed';ConsoleFallbackReturned=$false;DebugOutcome='NotAttempted';RecCallReturned=$false}
        $h.Events.Add($event);while($h.Events.Count -gt 8){$h.Events.RemoveAt(0);$h.Dropped++}
        $message=if($transition -eq 'failed'){$NormalMessage}elseif($transition -eq 'summary'){'ECC monitor still encounters profile-visit failures; episode count='+$h.EpisodeFailures+', total='+$h.Failures+', latest category='+$kind+'. Earlier effects can remain; observation does not replay the visit.'}elseif($transition -eq 'returned_owner_unverified'){'ECC later monitor profile visit returned, but cached process identity is unavailable. The earlier session failure remains unreconciled; no server recovery or action completion is verified.'}else{'ECC later monitor profile visit returned after an earlier failure on this cached context. It may have delegated lifecycle work or used an optional fallback; server recovery, completed actions and native release remain unverified.'}
        $level=if($transition -eq 'failed'){'ERROR'}elseif($transition -eq 'returned_after_failure'){'INFO'}else{'WARN'}
        # Keep the first original error in the existing normal logger/console.
        # Later summaries are fixed/count-only; no raw error or identity is held
        # for replay. Missing/throwing publication cannot abort the monitor visit.
        try{$event.NormalOutcome=_Log $message -Level $level -PassThru}catch{
            try{Write-Host ('[WARN][Monitor] ECC could not confirm normal monitor-notice publication. Processing observation='+$transition+', category='+$kind+'. Earlier effects remain; no work is replayed by this observer.') -ForegroundColor Yellow;$event.ConsoleFallbackReturned=$true}catch{}
        }
        if(Test-EccHumanDebugEnabled $SharedState.Settings){
            $event.DebugOutcome=Write-EccDiagnosticQueue $SharedState ServerManager ('Monitor profile processing: ECC visited a configured profile on its background monitor owner thread={0}; observation={1}, category={2}, branch={3}, cached identity evidence={4}, still current context={5}. Started UTC={6:o}, ended UTC={7:o}, processing={8:N2}ms; normal notice admission={9}, failures total/episode={10}/{11}, cancellations observed={12}, returns after failure={13}, returns with unverified owner={14}. Owner={15}, episode={16}, revision={17}, older transitions evicted={18}. A returned/delegated visit does not verify every optional check, server readiness/recovery, action completion or release. Earlier effects remain; this observer does not replay work. Monitor interval/worker queue wait, UI application/layout and cleanup are not measured; publication follows processing.' -f $event.Thread,$transition,$kind,$decisionSafe,$event.OwnerEvidence,$event.Active,$StartedUtc,$EndedUtc,$event.ExecutionMs,$event.NormalOutcome,$event.Failures,$event.EpisodeFailures,$event.Cancellations,$event.ReturnsAfterFailure,$event.UnverifiedReturns,$h.Id,$event.Episode,$event.Revision,$h.Dropped) DEBUG
        }
    }catch{} # Diagnostic/format failures cannot turn committed work into retry.
    try{if($event -and ('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){
        [Ecc.Diagnostics]::Note(('monitor-failure-episode owner={0} monitor={1} episode={2} revision={3} transition={4} category={5} branch={6} identityEvidence={7} current={8} startedUtc={9:o} endedUtc={10:o} executionMs={11} thread={12} failures={13} episodeFailures={14} cancellations={15} returned={16} unverifiedReturns={17} notice={18} evicted={19}' -f $h.Id,$h.OwnerId,$event.Episode,$event.Revision,$event.Transition,$event.Category,$event.Decision,$event.OwnerEvidence,$event.Active,$StartedUtc,$EndedUtc,$event.ExecutionMs.ToString('F3',[Globalization.CultureInfo]::InvariantCulture),$event.Thread,$event.Failures,$event.EpisodeFailures,$event.Cancellations,$event.ReturnsAfterFailure,$event.UnverifiedReturns,$event.NormalOutcome,$h.Dropped))
        $event.RecCallReturned=$true
    }}catch{} # Explicit REC is independent of the human publication attempt.
}
function Start-ServerMonitor {
    param([hashtable]$SharedState)
    Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)
    $monitorDebug=New-EccActivityDebugState $SharedState
    $monitorFailures=_NewMonitorFailureOwner
    Write-EccActivityDebug $monitorDebug 'owner' 'ready' 'monitor-started'
    Import-Module (Join-Path $PSScriptRoot GameLogParserWorker.psm1) -ErrorAction Stop
    Initialize-EccGameParserWorker $SharedState
    try{
    Import-Module (Join-Path $PSScriptRoot DashboardHealthWorker.psm1) -ErrorAction Stop
    Initialize-EccDashboardHealthWorker $SharedState
    _Log "Server monitor started."

    while (-not ($SharedState.ContainsKey('StopMonitor') -and $SharedState['StopMonitor'] -eq $true)) {
        $wait=[Diagnostics.Stopwatch]::StartNew()
        $captureHealthWait=[Diagnostics.Stopwatch]::StartNew()
        while($wait.Elapsed.TotalSeconds -lt 15){
            if($SharedState.StopMonitor -or $SharedState.AppClosing){return}
            # Nominal one-second health observation on this existing background
            # worker. Other monitor work can delay it; this is not a deadline or
            # a new timer, UI callback, pipe reader, or player-count recheck.
            if($captureHealthWait.ElapsedMilliseconds -ge 1000){
                _PollNativeCaptureHealth $SharedState
                $captureHealthWait.Restart()
            }
            # Drain resulting readiness/response events between semantic entries,
            # so a burst of headers cannot fill the bounded delivery queue.
            for($parserIndex=0;$parserIndex -lt 32;$parserIndex++){
                if($SharedState.StopMonitor -or $SharedState.AppClosing){return}
                Invoke-EccGameParserQueue -SharedState $SharedState -Limit 1
                Invoke-EccUiGameEvents -SharedState $SharedState
                if($SharedState.GameParserQueue.Count -eq 0){break}
            }
            Invoke-EccDashboardHealthWork $SharedState
            # Keep the normal idle cadence. Yield between full parser batches
            # without charging every 32 pending lines another tenth of a second.
            $parserDelayMs=if($SharedState.GameParserQueue.Count -gt 0){16}else{100}
            Start-Sleep -Milliseconds $parserDelayMs
        }
        if($SharedState.StopMonitor -or $SharedState.AppClosing){return}
        $monitorExitedEntries = @{}
        try {
            [void](Sync-RunningServersFromProcesses -SharedState $SharedState -RequireProfileEvidence -MonitorExitedEntries $monitorExitedEntries)
            $SharedState.ProcessDiscoveryStatus=@{UpdatedUtc=[datetime]::UtcNow;Error=''}
        } catch {
            $SharedState.ProcessDiscoveryStatus=@{UpdatedUtc=[datetime]::UtcNow;Error=$_.Exception.Message}
            _Log ('Background process discovery failed: '+$_.Exception.Message) -Level WARN
        }
        Write-EccActivityDebug $monitorDebug 'discovery' ([string]$SharedState.ProcessDiscoveryStatus.Error+'|'+(@($SharedState.RunningServers.Keys|Sort-Object) -join '|')) $(if($SharedState.ProcessDiscoveryStatus.Error){'monitor-discovery-failed'}else{'monitor-discovery-changed'}) $SharedState.RunningServers.Count
        $tickStartedAt = Get-Date
        $profileCount = 0
        $runningCount = 0
        $totalProfileElapsedMs = 0
        $slowProfiles = New-Object 'System.Collections.Generic.List[string]'
        try { $profileCount = @($SharedState.Profiles.Keys).Count } catch { $profileCount = 0 }
        try { $runningCount = if ($SharedState.RunningServers) { $SharedState.RunningServers.Count } else { 0 } } catch { $runningCount = 0 }
        _Log "Monitor tick: profiles=$profileCount running=$runningCount" -Level DEBUG

        _RetireMonitorFailureRows $SharedState $monitorFailures
        foreach ($prefix in @($SharedState.Profiles.Keys)) {
            $monitorDecision='checked'
            $profileStartedAt = Get-Date
            $profile = $null
            $monitorIdentity=_GetMonitorFailureIdentity $SharedState $prefix
            $monitorStartedUtc=[datetime]::UtcNow;$monitorVisitTick=[Diagnostics.Stopwatch]::GetTimestamp();$monitorFailure=$null;$monitorFailureMessage=''
            try {
                $profile = $SharedState.Profiles[$prefix]
                if($SharedState.FailedPriorityLaunches -and $SharedState.FailedPriorityLaunches[$prefix+':Server']){$monitorDecision='owned-failed-launch';continue}
                if(Test-EccPzLifecyclePending $SharedState $prefix){$monitorDecision='owned-pz-lifecycle';continue}
                $trackedEntry = $SharedState.RunningServers[$prefix]
                $observedExit = $trackedEntry -and ($trackedEntry.NativeExitObserved -or
                    ($monitorExitedEntries -and [object]::ReferenceEquals($trackedEntry,$monitorExitedEntries[$prefix])))
                # Palworld REST polling (only when server is running)
                if ($null -ne $profile.RestEnabled -and [bool]$profile.RestEnabled) {
                    $onlyWhenRunning = $true
                    if ($null -ne $profile.RestPollOnlyWhenRunning) {
                        $onlyWhenRunning = [bool]$profile.RestPollOnlyWhenRunning
                    }

                    _Log "Monitor REST check: prefix=$prefix enabled=$($profile.RestEnabled) onlyWhenRunning=$onlyWhenRunning running=$($SharedState.RunningServers.ContainsKey($prefix))" -Level DEBUG

                    if (-not $onlyWhenRunning -or ($trackedEntry -and -not $observedExit)) {
                        Update-PalworldRestState -Profile $profile -SharedState $SharedState -Prefix $prefix
                    }
                }

                try {
                    if (-not $observedExit -and $SharedState.RunningServers.ContainsKey($prefix) -and (_TestProfileGame -Profile $profile -KnownGame '7DaysToDie')) {
                        [void](_Refresh7DaysToDiePlayers -Prefix $prefix -Profile $profile -SharedState $SharedState)
                    }
                } catch {
                    _LogProfileError -Prefix $prefix -Profile $profile -Action 'refresh-players' -Function '_Refresh7DaysToDiePlayers' -Message '7 Days to Die player refresh failed.' -ErrorRecord $_ -Fallback 'ECC kept the last trusted player snapshot and will retry the refresh on the next monitor tick.' -Recovery 'degraded but still running; player refresh retry pending next tick'
                }
                try {
                    if (-not $observedExit -and $SharedState.RunningServers.ContainsKey($prefix) -and (_TestProfileGame -Profile $profile -KnownGame 'Hytale')) {
                        [void](_RefreshHytalePlayers -Prefix $prefix -Profile $profile -SharedState $SharedState)
                    }
                } catch {
                    _LogProfileError -Prefix $prefix -Profile $profile -Action 'refresh-players' -Function '_RefreshHytalePlayers' -Message 'Hytale player refresh failed.' -ErrorRecord $_ -Fallback 'ECC kept the last trusted player snapshot and will retry the refresh on the next monitor tick.' -Recovery 'degraded but still running; player refresh retry pending next tick'
                }
                try {
                    if (-not $observedExit -and $SharedState.RunningServers.ContainsKey($prefix) -and (_TestProfileGame -Profile $profile -KnownGame 'Minecraft')) {
                        [void](_RefreshMinecraftPlayers -Prefix $prefix -Profile $profile -SharedState $SharedState)
                    }
                } catch {
                    _LogProfileError -Prefix $prefix -Profile $profile -Action 'refresh-players' -Function '_RefreshMinecraftPlayers' -Message 'Minecraft player refresh failed.' -ErrorRecord $_ -Fallback 'ECC kept the last trusted Minecraft player snapshot and will retry the refresh on the next monitor tick.' -Recovery 'degraded but still running; player refresh retry pending next tick'
                }

                # ── Auto-save and scheduled restart (only when server is running) ──
                if (-not $observedExit -and $SharedState.RunningServers.ContainsKey($prefix)) {
                    $shutdownNow = $false
                    if ($SharedState.ShutdownFlags -and $SharedState.ShutdownFlags.ContainsKey($prefix)) {
                        $shutdownNow = [bool]$SharedState.ShutdownFlags[$prefix]
                    }
                    if (-not $shutdownNow) {
                        $startupHandled = $false
                        try { $startupHandled = (_CheckStartupHealth -Prefix $prefix -Profile $profile -SharedState $SharedState) } catch {
                            $monitorDecision = 'failed'
                            $monitorFailure = $_
                            $monitorFailureMessage = "Startup health processing was interrupted for $prefix. Check the process registration, Game Log and retry schedule."
                            continue
                        }
                        if ($startupHandled) { $monitorDecision='startup-handled';continue }
                        $idleHandled = $false
                        try { $idleHandled = (_CheckIdleShutdown -Prefix $prefix -Profile $profile -SharedState $SharedState) } catch {
                            $monitorDecision = 'failed'
                            $monitorFailure = $_
                            $monitorFailureMessage = "Idle shutdown processing was interrupted for $prefix. Check server status, the Game Log and the idle timer."
                            continue
                        }
                        if ($idleHandled) { $monitorDecision='idle-handled';continue }
                        try { _CheckAutoSave -Prefix $prefix -Profile $profile -SharedState $SharedState } catch {
                            try {
                                _LogProfileError -Prefix $prefix -Profile $profile -Action 'autosave-check' -Function '_CheckAutoSave' -Message 'Auto-save check failed.' -ErrorRecord $_ -CategoryOnly -Fallback 'The game-side save outcome is unconfirmed.' -Recovery 'The monitor will check the interval on its next pass. Check the server before requesting another save.'
                            } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
                        }
                        try { _CheckScheduledRestart -Prefix $prefix -Profile $profile -SharedState $SharedState } catch {
                            try {
                                _LogProfileError -Prefix $prefix -Profile $profile -Action 'scheduled-restart-check' -Function '_CheckScheduledRestart' -Message 'Scheduled restart check was interrupted.' -ErrorRecord $_ -CategoryOnly -Fallback 'The check may already have changed timers or attempted a stop or launch.' -Recovery 'Check the current process, Game Log and retry schedule before requesting another restart.'
                            } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
                            $monitorDecision='scheduled-restart-handled'
                            continue
                        }
                    }
                }

                # Safe property access for OrderedDictionary
                $autoRestart = $true
                if ($null -ne $profile.EnableAutoRestart) {
                    $autoRestart = [bool]$profile.EnableAutoRestart
                }
                if (-not $autoRestart) {
                    _ClearPendingAutoRestart -Prefix $prefix -SharedState $SharedState
                }

                $scheduledRestartHandled = $false
                if ($SharedState.PendingScheduledRestarts -and $SharedState.PendingScheduledRestarts.ContainsKey($prefix)) {
                    try {
                        $scheduledRestartHandled = [bool](_ProcessPendingScheduledRestart -Prefix $prefix -Profile $profile -SharedState $SharedState)
                    } catch {
                        $scheduledRestartHandled = $true
                        try {
                            _LogProfileError -Prefix $prefix -Profile $profile -Action 'pending-scheduled-restart' -Function '_ProcessPendingScheduledRestart' -Message 'Scheduled restart recovery was interrupted.' -ErrorRecord $_ -CategoryOnly -Fallback 'The launch outcome and current retry state require verification.' -Recovery 'Check the current process, Game Log and retry schedule before requesting another restart.'
                        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
                    }
                }
                if ($scheduledRestartHandled) {
                    $monitorDecision='scheduled-restart-handled'
                    continue
                }

                if (-not $autoRestart) {
                    $monitorDecision='auto-restart-disabled'
                    continue
                }

                if ($SharedState.PendingAutoRestarts -and $SharedState.PendingAutoRestarts.ContainsKey($prefix)) {
                    try {
                        [void](_ProcessPendingAutoRestart -Prefix $prefix -Profile $profile -SharedState $SharedState)
                    } catch {
                        $restartError = $_
                        try {
                            $timer = switch (_GetRecoveryEntryState $SharedState.PendingAutoRestarts $prefix) {
                                present { 'ECC found an automatic restart entry for this profile.' }
                                absent  { 'ECC found no automatic restart entry for this profile.' }
                                unknown { 'ECC could not verify the automatic restart entry for this profile.' }
                            }
                            $registration = switch (_GetRecoveryEntryState $SharedState.RunningServers $prefix) {
                                present { 'ECC found a process registration.' }
                                absent  { 'ECC found no process registration.' }
                                unknown { 'ECC could not verify process registration.' }
                            }
                            _LogProfileError -Prefix $prefix -Profile $profile -Action 'pending-auto-restart' -Function '_ProcessPendingAutoRestart' -Message 'Automatic restart processing was interrupted.' -ErrorRecord $restartError -CategoryOnly -Fallback "$timer $registration" -Recovery 'Check current server status and the Game Log before requesting another start.'
                        } catch { Set-EccDiagnosticPublication $SharedState ServerManager Failed }
                    }
                }

                # Safe check for shutdown flag using property access instead of ContainsKey
                $shutdownFlag = $false
                if ($null -ne $SharedState.ShutdownFlags) {
                    $shutdownFlag = $SharedState.ShutdownFlags[$prefix]
                    if ($shutdownFlag -eq $true) { continue }
                }

                $hasEntry = $SharedState.RunningServers.ContainsKey($prefix)
                _Log "Monitor check: prefix=$prefix autoRestart=$autoRestart shutdownFlag=$shutdownFlag hasEntry=$hasEntry" -Level DEBUG

                if (-not $hasEntry) {
                    continue
                }

                $entry = $SharedState.RunningServers[$prefix]
                if (-not $entry) { continue }

                $nativeStatus=if($entry.NativeExitObserved){@{Running=$false}}else{_GetNativeServerStatus $prefix -RetainExitedEntry}
                $liveness=_ObserveLegacyServerLiveness $entry $profile $nativeStatus $SharedState
                if($liveness.Running -or $liveness.RunningKnown -eq $false){continue}

                _CompleteMonitoredServerExit $prefix $profile $SharedState $entry $monitorDebug
            }
            catch {
                $monitorDecision='failed'
                $monitorFailure=$_;$monitorFailureMessage="Error in monitor loop for $prefix : $_"
            }
            finally {
                $elapsedMs = [int][Math]::Round(((Get-Date) - $profileStartedAt).TotalMilliseconds)
                $monitorEndedUtc=[datetime]::UtcNow;$monitorVisitMs=([Diagnostics.Stopwatch]::GetTimestamp()-$monitorVisitTick)*1000.0/[Diagnostics.Stopwatch]::Frequency
                try{_ObserveMonitorProfileOutcome $SharedState $monitorFailures $prefix $monitorIdentity $monitorFailure $monitorFailureMessage $monitorDecision $monitorStartedUtc $monitorEndedUtc $monitorVisitMs}catch{}
                Write-EccActivityDebug $monitorDebug ('profile:'+$prefix) $monitorDecision ('monitor-profile-'+$monitorDecision)
                $profileSlowThresholdMs = _GetMonitorSlowProfileThresholdMs -Profile $profile
                $totalProfileElapsedMs += $elapsedMs
                _LogMonitorProfileDuration -Prefix $prefix -Profile $profile -ElapsedMs $elapsedMs
                if ($elapsedMs -ge $profileSlowThresholdMs) {
                    $slowProfiles.Add("${prefix}:${elapsedMs}ms") | Out-Null
                }
            }
        }

        $tickElapsedMs = [int][Math]::Round(((Get-Date) - $tickStartedAt).TotalMilliseconds)
        $slowSummary = if ($slowProfiles.Count -gt 0) { $slowProfiles -join ', ' } else { 'none' }
        _Log "Monitor tick complete: total=${tickElapsedMs}ms profileWork=${totalProfileElapsedMs}ms slowProfiles=$slowSummary" -Level DEBUG
        foreach($slot in @($monitorDebug.States.Keys)){if($slot -match '^(profile|action):(.+)$' -and -not $SharedState.Profiles.ContainsKey($Matches[2])){$monitorDebug.States.Remove($slot)}}
    }
    }finally{
        Write-EccActivityDebug $monitorDebug 'owner' 'released' 'monitor-stopped'
        try{if($SharedState.DashboardHealthThreadId -eq [Threading.Thread]::CurrentThread.ManagedThreadId){Complete-EccDashboardHealthWorker $SharedState}}
        finally{Complete-EccGameParserWorker $SharedState}
        # Only returned existing cleanup permits retirement of this evidence.
        # Either cleanup throw skips this observer-retirement boundary.
        _RetireMonitorFailureRows $SharedState $monitorFailures -All
    }
}

# -----------------------------------------------------------------------------
#  SOURCE RCON PROTOCOL  -  Pure .NET, no external dependencies
#  Packet layout: [int32 size][int32 id][int32 type][body string][0x00 0x00]
#  Type 3 = SERVERDATA_AUTH
#  Type 2 = SERVERDATA_AUTH_RESPONSE / SERVERDATA_EXECCOMMAND
#  Type 0 = SERVERDATA_RESPONSE_VALUE
# -----------------------------------------------------------------------------
function Invoke-RconCommand {
    param(
        [Alias('Host')][string]$Address = '127.0.0.1',
        [int]   $Port     = 25575,
        [string]$Password,
        [string]$Command,
        [int]   $TimeoutMs = 5000,
        [switch]$CaptureDebug,
        [switch]$LoginOnly,
        [switch]$RequireLogin
    )
    $tcpOutcome=New-EccTcpCommandOutcome rcon;$tcpOutcome.BytesRead=0L
    $commandResult=$null
    function _RconPacket {
        param([int]$Id, [int]$Type, [string]$Body)
        $bodyBytes  = [System.Text.Encoding]::UTF8.GetBytes($Body)
        # size = 4 (id) + 4 (type) + body + 2 (null terminators)
        $size       = 4 + 4 + $bodyBytes.Length + 2
        $packet     = [System.Collections.Generic.List[byte]]::new()
        # Write size as little-endian int32
        $packet.AddRange([System.BitConverter]::GetBytes([int32]$size))
        $packet.AddRange([System.BitConverter]::GetBytes([int32]$Id))
        $packet.AddRange([System.BitConverter]::GetBytes([int32]$Type))
        $packet.AddRange($bodyBytes)
        $packet.Add(0)   # null terminator 1
        $packet.Add(0)   # null terminator 2
        # Keep byte[] as one pipeline value. An unrolled Object[] binds to
        # BinaryWriter.Write(bool), sending one byte instead of an RCON packet.
        return ,$packet.ToArray()
    }

    function _ReadInt32 {
        param([System.IO.BinaryReader]$Reader)
        $tcpOutcome.HeaderEof=$false
        $bytes = $Reader.ReadBytes(4)
        $tcpOutcome.BytesRead+=[long]$bytes.Length
        if ($bytes.Length -lt 4) {
            if ($bytes.Length -eq 0) {
                $tcpOutcome.HeaderEof=$true
                throw [System.IO.EndOfStreamException]::new("Connection closed unexpectedly")
            }
            $tcpOutcome.ReadFailure='short_header'
            throw "Connection closed unexpectedly"
        }
        return [System.BitConverter]::ToInt32($bytes, 0)
    }

    function _ReadPacket {
        param([System.IO.BinaryReader]$Reader)
        $size = _ReadInt32 $Reader
        if ($size -lt 10 -or $size -gt 4096) { $tcpOutcome.ReadFailure='invalid_size';throw "Invalid RCON packet size: $size" }
        $data = $Reader.ReadBytes($size)
        $tcpOutcome.BytesRead+=[long]$data.Length
        if ($data.Length -lt $size) { $tcpOutcome.ReadFailure='incomplete_packet';throw "Incomplete RCON packet" }
        $id   = [System.BitConverter]::ToInt32($data, 0)
        $type = [System.BitConverter]::ToInt32($data, 4)
        # Body is everything from byte 8 to end minus the 2 null terminators
        $bodyLen = $size - 4 - 4 - 2
        $body = if ($bodyLen -gt 0) {
            [System.Text.Encoding]::UTF8.GetString($data, 8, $bodyLen)
        } else { '' }
        $shapeValid=($data[$size-2] -eq 0 -and $data[$size-1] -eq 0)
        if(-not $shapeValid){$tcpOutcome.InvalidFrames++}
        return @{ Id = $id; Type = $type; Body = $body; FrameShapeValid=$shapeValid }
    }

    $tcp    = $null
    $stream = $null
    $reader = $null
    $writer = $null
    $dbg    = New-Object 'System.Collections.Generic.List[string]'

    try {
        if(Test-EccBackupCommand $Command){throw 'ECC does not request server backups.'}
        $tcpOutcome.Phase='connect';$tcpOutcome.Connect='attempted'
        if ($CaptureDebug) { $dbg.Add('RCON connect attempted; destination and command withheld.') | Out-Null }
        # Connect
        $tcp = [System.Net.Sockets.TcpClient]::new()
        $tcp.ReceiveTimeout = $TimeoutMs
        $tcp.SendTimeout    = $TimeoutMs

        $connectResult = $tcp.BeginConnect($Address, $Port, $null, $null)
        $connected     = $connectResult.AsyncWaitHandle.WaitOne($TimeoutMs)
        if (-not $connected -or -not $tcp.Connected) {
            $tcpOutcome.Connect='unconfirmed'
            throw "Could not connect to $Address`:$Port within ${TimeoutMs}ms"
        }
        $tcp.EndConnect($connectResult)
        $tcpOutcome.Connect='returned'
        if ($CaptureDebug) { $dbg.Add("connected") | Out-Null }

        $stream = $tcp.GetStream()
        $reader = [System.IO.BinaryReader]::new($stream)
        $writer = [System.IO.BinaryWriter]::new($stream)

        # Authenticate (type 3, id 1)
        $tcpOutcome.Phase='auth_write';$tcpOutcome.Auth='attempted'
        $authPacket = _RconPacket -Id 1 -Type 3 -Body $Password
        $writer.Write($authPacket)
        $writer.Flush()
        if ($CaptureDebug) { $dbg.Add("auth sent") | Out-Null }

        # Read auth response - server sends two packets on auth
        $tcpOutcome.Phase='auth_read'
        $resp1 = _ReadPacket $reader
        $tcpOutcome.AuthFrames++
        # Some servers send an empty type-0 first, then the auth response
        if ($resp1.Type -eq 0) {
            $resp1 = _ReadPacket $reader
            $tcpOutcome.AuthFrames++
        }
        $tcpOutcome.AuthEnd='auth_response'

        if ($resp1.Id -eq -1) {
            $tcpOutcome.Auth='refused'
            throw "RCON authentication failed - wrong password"
        }
        $tcpOutcome.Auth=if($resp1.Id -eq 1 -and $resp1.Type -eq 2 -and $resp1.FrameShapeValid -and $resp1.Body.Length -eq 0){'response_shape_accepted'}else{'unconfirmed'}
        if(($LoginOnly -or $RequireLogin) -and $tcpOutcome.Auth -eq 'unconfirmed'){throw 'Unconfirmed RCON login.'}
        if($LoginOnly){
            $tcpOutcome.LegacySuccess=$true;$tcpOutcome.Outcome='adapter_returned';$tcpOutcome.Phase='complete'
            $commandResult=@{Success=$true}
            return $commandResult
        }
        if ($CaptureDebug) { $dbg.Add("auth response: $($tcpOutcome.Auth); text withheld") | Out-Null }

        # Send command (type 2, id 2)
        $tcpOutcome.Phase='command_write';$tcpOutcome.Command='attempted'
        $cmdPacket = _RconPacket -Id 2 -Type 2 -Body $Command
        $writer.Write($cmdPacket)
        $writer.Flush()
        $tcpOutcome.Command='write_returned'
        if ($CaptureDebug) { $dbg.Add("command sent") | Out-Null }

        # Read response - collect all packets with id=2
        $responseBody = [System.Text.StringBuilder]::new()
        $deadline     = (Get-Date).AddMilliseconds($TimeoutMs)

        $receivedResponsePacket = $false
        $tcpOutcome.Phase='response_read';$tcpOutcome.ResponseEnd='deadline'
        while ((Get-Date) -lt $deadline) {
            try {
                $resp = _ReadPacket $reader
                if ($resp.Id -eq 2) {
                    $receivedResponsePacket = $true
                    $tcpOutcome.ResponseFrames++
                    if($resp.Type -ne 0){$tcpOutcome.InvalidFrames++}
                    $responseBody.Append($resp.Body) | Out-Null
                    $tcpOutcome.ResponseCharacters=[long]$responseBody.Length
                    # Preserve the existing heuristic; it is not an end marker.
                    if ($resp.Body.Length -lt 4086) { $tcpOutcome.ResponseEnd='short_body_heuristic';break }
                }else{$tcpOutcome.OtherFrames++}
            } catch {
                $readKind=Get-EccTcpFailureKind $_
                if ($readKind -eq 'eof' -and $tcpOutcome.HeaderEof -and $receivedResponsePacket) {
                    $tcpOutcome.ResponseEnd='eof_after_output'
                    if ($CaptureDebug) { $dbg.Add("response stream closed after command output") | Out-Null }
                    break
                }
                $tcpOutcome.ResponseEnd=if($readKind -eq 'eof' -and $tcpOutcome.HeaderEof){'eof_before_output'}else{'read_error'}
                if($tcpOutcome.ReadFailure -eq 'none'){$tcpOutcome.ReadFailure=$readKind}
                $tcpOutcome.FailurePhase='response_read';$tcpOutcome.Failure=$readKind
                break
            }
        }

        if ($CaptureDebug) { $dbg.Add("response length: $($responseBody.Length)") | Out-Null }
        $tcpOutcome.LegacySuccess=$true;$tcpOutcome.Outcome='adapter_returned';$tcpOutcome.Phase='complete'
        $commandResult=@{
            Success  = $true
            Response = $responseBody.ToString().Trim()
            Debug    = @($dbg)
        }
        return $commandResult
    }
    catch {
        $tcpOutcome.FailurePhase=$tcpOutcome.Phase;$tcpOutcome.Failure=Get-EccTcpFailureKind $_;$tcpOutcome.Outcome='failed'
        if($tcpOutcome.Connect -eq 'attempted'){$tcpOutcome.Connect='threw'}
        if($tcpOutcome.Auth -eq 'attempted'){$tcpOutcome.Auth='unconfirmed'}
        if($tcpOutcome.Phase -eq 'auth_read'){$tcpOutcome.AuthEnd=if($tcpOutcome.Failure -eq 'eof'){'eof'}else{'read_error'};if($tcpOutcome.ReadFailure -eq 'none'){$tcpOutcome.ReadFailure=$tcpOutcome.Failure}}
        if($tcpOutcome.Command -eq 'attempted'){$tcpOutcome.Command='threw'}
        $commandResult=@{
            Success  = $false
            Response = ''
            Error    = "$_"
            Debug    = @($dbg)
        }
        return $commandResult
    }
    finally {
        if ($reader) { try { $reader.Close() } catch {} }
        if ($writer) { try { $writer.Close() } catch {} }
        if ($stream) { try { $stream.Close() } catch {} }
        if ($tcp)    { try { $tcp.Close()    } catch {} }
        Complete-EccTcpCommandOutcome $tcpOutcome $script:State $commandResult
    }
}

# -----------------------------------------------------------------------------
#  TELNET COMMAND  -  Plain-text TCP protocol used by 7 Days to Die
#
#  Exchange flow:
#    Server sends  : "Please enter password:\r\n"
#    Client sends  : "<password>\r\n"
#    Server sends  : "Logon successful.\r\n"
#    Client sends  : "<command>\r\n"
#    Server sends  : response lines, ends with a bare ">" prompt line
#    Client sends  : "exit\r\n"  (clean disconnect)
#
#  Poll deadlines do not bound a subsequent blocking read; retain uncertainty.
# -----------------------------------------------------------------------------
function Invoke-TelnetCommand {
    param(
        [Alias('Host')][string]$Address = '127.0.0.1',
        [int]   $Port      = 8081,
        [string]$Password  = '',
        [string]$Command   = '',
        [int]   $TimeoutMs = 6000,
        [switch]$CaptureDebug,
        [switch]$LoginOnly,
        [switch]$RequireLogin
    )

    $tcpOutcome=New-EccTcpCommandOutcome telnet
    $commandResult=$null
    $tcp    = $null
    $stream = $null
    $reader = $null
    $writer = $null

    # Read lines from the stream until the deadline or StopPattern matches.
    # DataAvailable cannot certify a complete line or a hard ReadLine deadline.
    function _TelnetRead {
        param(
            [System.IO.StreamReader]$R,
            [string]$StopPattern,
            [datetime]$Until,
            [hashtable]$ReadEvidence
        )
        $lines = [System.Collections.Generic.List[string]]::new()
        $ReadEvidence.End='deadline';$ReadEvidence.Lines=$lines;$ReadEvidence.Characters=0L
        try{
        while ((Get-Date) -lt $Until) {
            if ($R.BaseStream.DataAvailable) {
                $line = $R.ReadLine()
                if ($null -eq $line) { $ReadEvidence.End='eof';break }
                $lines.Add($line)
                $ReadEvidence.Characters+=[long]$line.Length
                if ($StopPattern -and $line -match $StopPattern) { $ReadEvidence.End='pattern';break }
            } else {
                Start-Sleep -Milliseconds 50
            }
        }
        }catch{$ReadEvidence.End='read_error';$ReadEvidence.Failure=Get-EccTcpFailureKind $_;throw}
        return $lines
    }

    $dbg = New-Object 'System.Collections.Generic.List[string]'

    try {
        if(Test-EccBackupCommand $Command){throw 'ECC does not request server backups.'}
        $tcpOutcome.Phase='connect';$tcpOutcome.Connect='attempted'
        if ($CaptureDebug) { $dbg.Add('Telnet connect attempted; destination and command withheld.') | Out-Null }

        $tcp = [System.Net.Sockets.TcpClient]::new()
        $tcp.ReceiveTimeout = $TimeoutMs
        $tcp.SendTimeout    = $TimeoutMs

        $ar        = $tcp.BeginConnect($Address, $Port, $null, $null)
        $connected = $ar.AsyncWaitHandle.WaitOne($TimeoutMs)
        if (-not $connected -or -not $tcp.Connected) {
            $tcpOutcome.Connect='unconfirmed'
            throw "Could not connect to ${Address}:${Port} within ${TimeoutMs}ms"
        }
        $tcp.EndConnect($ar)
        $tcpOutcome.Connect='returned'

        $stream          = $tcp.GetStream()
        $reader          = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8)
        $writer          = [System.IO.StreamWriter]::new($stream, [System.Text.Encoding]::UTF8)
        $writer.AutoFlush = $true
        $writer.NewLine   = "`r`n"

        $deadline = (Get-Date).AddMilliseconds($TimeoutMs)

        # Step 1: Kick the server with a blank line so it prints a prompt (some builds require this)
        $tcpOutcome.Phase='initial_write';$tcpOutcome.InitialWrite='attempted'
        try { $writer.WriteLine('');$tcpOutcome.InitialWrite='returned' } catch { $tcpOutcome.InitialWrite='threw' }
        if ($CaptureDebug) { $dbg.Add("initial newline: $($tcpOutcome.InitialWrite)") | Out-Null }

        # Step 2: Wait for password prompt (case-insensitive)
        $tcpOutcome.Phase='prompt_read';$promptRead=@{}
        try{$prompt = _TelnetRead -R $reader -StopPattern '(?i)password' -Until $deadline -ReadEvidence $promptRead}
        finally{$tcpOutcome.PromptEnd=$promptRead.End;$tcpOutcome.PromptLines=[long]$promptRead.Lines.Count;if($promptRead.Failure){$tcpOutcome.ReadFailure=$promptRead.Failure}}
        if ($CaptureDebug -and $prompt.Count -gt 0) {
            $dbg.Add("prompt received ($($prompt.Count) lines; text withheld)") | Out-Null
        }

        # Step 3: Authenticate (even if prompt was not seen)
        if(($LoginOnly -or $RequireLogin) -and $promptRead.End -ne 'pattern'){throw 'Missing Telnet password prompt.'}
        $tcpOutcome.Phase='auth_write';$tcpOutcome.Auth='attempted'
        $writer.WriteLine($Password)
        $deadline  = (Get-Date).AddMilliseconds($TimeoutMs)
        $tcpOutcome.Phase='auth_read';$authRead=@{}
        try{$authLines = _TelnetRead -R $reader -StopPattern '(?i)successful|incorrect|failed' -Until $deadline -ReadEvidence $authRead}
        finally{$tcpOutcome.AuthEnd=$authRead.End;$tcpOutcome.AuthLines=[long]$authRead.Lines.Count;if($authRead.Failure){$tcpOutcome.ReadFailure=$authRead.Failure}}
        $authText  = $authLines -join ' '
        if ($CaptureDebug) { $dbg.Add("authentication response received ($($authLines.Count) lines; text withheld)") | Out-Null }

        if ($authText -match 'incorrect|failed|wrong') {
            $tcpOutcome.Auth='refused'
            throw "Telnet authentication failed for ${Address}:${Port} - check TelnetPassword in profile and serverconfig.xml"
        }
        $tcpOutcome.Auth=if($authText -match 'successful'){'success_pattern_observed'}else{'unconfirmed'}
        if(($LoginOnly -or $RequireLogin) -and $authText -notmatch '(?i)\b(?:authentication|login|logon) successful[.!]?\s*$'){
            $tcpOutcome.Auth='unconfirmed'
            throw 'Unconfirmed Telnet login.'
        }
        if($LoginOnly){
            $tcpOutcome.LegacySuccess=$true;$tcpOutcome.Outcome='adapter_returned';$tcpOutcome.Phase='complete'
            $commandResult=@{Success=$true}
            return $commandResult
        }
        if ($authLines.Count -eq 0 -and $prompt.Count -eq 0) {
            throw "No telnet prompt/auth response from ${Address}:${Port} (server may not be listening on this port)"
        }

        # Step 3: Send command
        $tcpOutcome.Phase='command_write';$tcpOutcome.Command='attempted'
        $writer.WriteLine($Command)
        $tcpOutcome.Command='write_returned'
        $deadline  = (Get-Date).AddMilliseconds($TimeoutMs)
        if ($CaptureDebug) { $dbg.Add("sent command") | Out-Null }

        # Read until the bare ">" prompt appears - that signals end of output
        $tcpOutcome.Phase='response_read';$responseRead=@{}
        try{$respLines = _TelnetRead -R $reader -StopPattern '^>\s*$' -Until $deadline -ReadEvidence $responseRead}
        finally{
            $tcpOutcome.ResponseEnd=if($responseRead.End -eq 'pattern'){'prompt'}else{$responseRead.End}
            $tcpOutcome.ResponseLines=[long]$responseRead.Lines.Count;$tcpOutcome.ResponseCharacters=[long]$responseRead.Characters
            if($responseRead.Failure){$tcpOutcome.ReadFailure=$responseRead.Failure}
        }

        # Step 4: Clean disconnect
        if($RequireLogin -and $tcpOutcome.ResponseEnd -ne 'prompt'){throw 'Telnet response unconfirmed.'}
        $tcpOutcome.Phase='exit_write';$tcpOutcome.ExitWrite='attempted'
        try { $writer.WriteLine('exit');$tcpOutcome.ExitWrite='returned' } catch { $tcpOutcome.ExitWrite='threw' }

        # Strip the trailing prompt and blanks
        $cleanLines = $respLines | Where-Object { $_ -notmatch '^>\s*$' -and $_.Trim() -ne '' }
        $response   = ($cleanLines -join "`n").Trim()
        if ($CaptureDebug) { $dbg.Add("response lines: $($respLines.Count)") | Out-Null }

        $tcpOutcome.LegacySuccess=$true;$tcpOutcome.Outcome='adapter_returned';$tcpOutcome.Phase='complete'
        $commandResult=@{ Success = $true; Response = $response; Debug = @($dbg) }
        return $commandResult
    }
    catch {
        $tcpOutcome.FailurePhase=$tcpOutcome.Phase;$tcpOutcome.Failure=Get-EccTcpFailureKind $_;$tcpOutcome.Outcome='failed'
        if($tcpOutcome.Connect -eq 'attempted'){$tcpOutcome.Connect='threw'}
        if($tcpOutcome.Auth -eq 'attempted'){$tcpOutcome.Auth='unconfirmed'}
        if($tcpOutcome.Command -eq 'attempted'){$tcpOutcome.Command='threw'}
        $commandResult=@{ Success = $false; Response = ''; Error = "$_"; Debug = @($dbg) }
        return $commandResult
    }
    finally {
        if ($reader) { try { $reader.Close() } catch {} }
        if ($writer) { try { $writer.Close() } catch {} }
        if ($stream) { try { $stream.Close() } catch {} }
        if ($tcp)    { try { $tcp.Close()    } catch {} }
        Complete-EccTcpCommandOutcome $tcpOutcome $script:State $commandResult
    }
}

# -----------------------------------------------------------------------------
#  INVOKE RAW COMMAND STRING  -  UI helper for Command Catalog
#  Auto-selects best transport (Telnet > RCON > stdin) based on profile config
# -----------------------------------------------------------------------------
function Get-EccCommandFailure($Adapter) {
    # Only fixed categories cross into the desktop. Never forward raw API errors.
    if(!$Adapter){return 'missing'}
    $e=$Adapter.Evidence
    if($Adapter.Status -in 408,504 -or 'deadline' -in @($e.responseEnd,$e.authEnd,$e.promptEnd) -or
       'timeout' -in @($e.failure,$e.readFailure) -or $Adapter.Error -match 'timed?\s*out'){return 'timeout'}
    if(($Adapter.Status -ge 400 -and $Adapter.Status -lt 500) -or $Adapter.Error -match 'authentication failed|rejected|unauthorized'){return 'rejected'}
    if($e.connect -eq 'threw' -or $Adapter.Error -match 'connection refused|actively refused|unable to connect|cannot connect|failed to connect'){return 'connection'}
    if($e.responseEnd -in 'eof_before_output','read_error' -or $e.invalidFrames){return 'missing'}
    return 'uncertain'
}

function Invoke-ServerCommandText {
    param(
        [string]$Prefix,
        [string]$Command,
        [switch]$ForceRest,
        [switch]$ForceSatisfactoryApi,
        [switch]$VerboseDebug,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null,
        [switch]$DesktopLocal,
        [hashtable]$DesktopProfile,
        [scriptblock]$DesktopGuard
    )
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan11 = [Ecc.Diagnostics]::Begin('function:Invoke-ServerCommandText', 'ServerManager.psm1:9115', $null)
        [Ecc.Diagnostics]::CommandCategory($Command, [bool]$ForceRest, [bool]$ForceSatisfactoryApi)
        [Ecc.Diagnostics]::Profile($Prefix)
        $commandTransportClock=[Diagnostics.Stopwatch]::StartNew();$__eccDiagResult11=$null
        if($OperationContext){$OperationContext.TraceDecision('command-transport-start',1)}
        try {
        $debug = New-Object 'System.Collections.Generic.List[string]'
    try {
        $prefix = $Prefix.ToUpper()
        $state  = if ($null -ne $SharedState) { $SharedState } else { $script:State }

    if ($null -eq $state -or -not $state.ContainsKey('Profiles')) {
        if($OperationContext){$OperationContext.TraceDecision('command-profile-missing',1)}
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] No profiles available" }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    if ([string]::IsNullOrWhiteSpace($Command)) {
        if($OperationContext){$OperationContext.TraceDecision('command-empty-refused',1)}
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Command is empty" }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    if (-not $state.Profiles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('command-profile-missing',1)}
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Profile '$prefix' not found" }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    $sourceProfile = $state.Profiles[$prefix]
    $profile = if($DesktopLocal -and $DesktopProfile){$DesktopProfile}else{$sourceProfile}
    if(($profile.Prefix -and $profile.Prefix -ne $prefix) -or ($sourceProfile.Prefix -and $sourceProfile.Prefix -ne $prefix) -or
       ($DesktopProfile -and (!$DesktopLocal -or !$DesktopGuard)) -or
       ($script:State -and ![object]::ReferenceEquals($script:State,$state))){
        return @{Success=$false;Message='Command target is unavailable. Reopen the selected profile.'}
    }
    if($Command -match '[\p{Cc}\u2028\u2029]' -or $Command -match '<(?:user|player)>'){
        return @{Success=$false;Message='Enter one line and fill in the player target before sending.'}
    }
    $selectedProtocol=if($DesktopLocal){$profile.EccDesktop.protocol}
    $selectedEntry=if($state.RunningServers){$state.RunningServers[$prefix]}
    $selectedSession=$selectedEntry.StartTime
    $selectedPid=$selectedEntry.Pid
    $selectedJob=if($state.PriorityLaunchJobs){$state.PriorityLaunchJobs[$prefix+':Server']}
    $assertTarget={
        param([switch]$BeforeSend)
        if($BeforeSend -and $DesktopLocal -and $DesktopGuard){$null=& $DesktopGuard}
        $entry=if($state.RunningServers){$state.RunningServers[$prefix]}
        $job=if($state.PriorityLaunchJobs){$state.PriorityLaunchJobs[$prefix+':Server']}
        if(![object]::ReferenceEquals($sourceProfile,$state.Profiles[$prefix]) -or
           ![object]::ReferenceEquals($selectedJob,$job) -or ![object]::ReferenceEquals($selectedEntry,$entry) -or
           $selectedSession -ne $entry.StartTime -or $selectedPid -ne $entry.Pid -or
           ($state.ProfileStoreBusy -and $BeforeSend)){
            throw 'Command target changed. Check server output before retrying.'
        }
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    $status = Get-ServerStatus -Prefix $prefix
    if ($status.RunningKnown -eq $false -or -not $status.Running) {
        if($OperationContext){$OperationContext.TraceDecision('command-server-offline',1)}
        return $( $__eccDiagResult11 = @{ Success = $false; Message = (_GetDiscoveryUnavailableMessage $status $profile); Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    $cmd = $Command.Trim()
    if(((_TestProfileGame $profile Satisfactory) -or $ForceSatisfactoryApi) -and (Test-EccBackupCommand $cmd)){
        return @{Success=$false;Message='ECC does not request server backups.';Debug=@()}
    }
    if ($VerboseDebug) { $debug.Add("raw cmd: $Command") | Out-Null }

    # If the user typed a REST-style verb, force REST routing immediately
    if (-not $ForceRest -and $cmd -match '^(GET|POST)\s+') {
        $ForceRest = $true
        if ($VerboseDebug) { $debug.Add("auto: detected REST verb, forcing REST") | Out-Null }
    }

    # Games that expect console commands WITHOUT a leading "/" (only when not REST)
    $noSlash = @('7DaysToDie', 'ProjectZomboid', 'Satisfactory', 'Valheim', 'Palworld')
    if (-not $ForceRest -and $cmd.StartsWith('/')) {
        foreach ($name in $noSlash) {
            if (_TestProfileGame -Profile $profile -KnownGame $name) {
                $cmd = $cmd.TrimStart('/')
                break
            }
        }
    }
    if ($VerboseDebug -and $cmd -ne $Command.Trim()) {
        $debug.Add("normalized cmd: $cmd") | Out-Null
    }

    # Satisfactory: map common console-style/admin commands to HTTPS API.
    # The dedicated server accepts these reliably via API, while stdin often
    # appears to succeed locally without affecting the live server.
    if ((_TestProfileGame -Profile $profile -KnownGame 'Satisfactory') -and -not $ForceRest -and -not $ForceSatisfactoryApi) {
        $rawSf = ($cmd -replace '^/','').Trim()
        $sfName = $rawSf
        $sfArgText = ''
        if ($rawSf -match '^([A-Za-z0-9_.]+)(?:\s+(.+))?$') {
            $sfName = $Matches[1]
            $sfArgText = if ($Matches.Count -ge 3) { "$($Matches[2])".Trim() } else { '' }
        }

        $sfCanonical = $sfName.ToLowerInvariant()
        $sfApiCmd = $null

        switch ($sfCanonical) {
            'save' { $sfApiCmd = if ($sfArgText) { "SaveGame $sfArgText" } else { 'SaveGame' } }
            'server.save' { $sfApiCmd = if ($sfArgText) { "SaveGame $sfArgText" } else { 'SaveGame' } }
            'savegame' { $sfApiCmd = if ($sfArgText) { "SaveGame $sfArgText" } else { 'SaveGame' } }
            'server.savegame' { $sfApiCmd = if ($sfArgText) { "SaveGame $sfArgText" } else { 'SaveGame' } }
            'players' { $sfApiCmd = 'QueryServerState' }
            'status' { $sfApiCmd = 'QueryServerState' }
            'querystate' { $sfApiCmd = 'QueryServerState' }
            'queryserverstate' { $sfApiCmd = 'QueryServerState' }
            'server.queryserverstate' { $sfApiCmd = 'QueryServerState' }
            'stop' { $sfApiCmd = 'Shutdown' }
            'quit' { $sfApiCmd = 'Shutdown' }
            'exit' { $sfApiCmd = 'Shutdown' }
            'shutdown' { $sfApiCmd = 'Shutdown' }
            'server.shutdown' { $sfApiCmd = 'Shutdown' }
        }

        if (!$sfApiCmd -and $rawSf -notmatch '^api\s*[:\s]' -and (Test-EccSatisfactorySaveCommand $rawSf)) {
            return @{Success=$false;Message='Send SaveGame separately with a save name you choose.';Debug=@()}
        }
        if ($sfApiCmd) {
            $cmd = $sfApiCmd
            $ForceSatisfactoryApi = $true
            if ($VerboseDebug) { $debug.Add("satisfactory: mapped $sfName -> API $cmd") | Out-Null }
        }
    }

    # Palworld: map console-style commands to REST (stdin is unreliable)
    if (_TestProfileGame -Profile $profile -KnownGame 'Palworld') {
        $alreadyVerb = ($cmd -match '^(GET|POST)\s+/')
        function _SplitArgs([string]$text) {
            $args = @()
            if ([string]::IsNullOrWhiteSpace($text)) { return $args }
            $sb = New-Object System.Text.StringBuilder
            $inQuote = $false
            foreach ($ch in $text.ToCharArray()) {
                if ($ch -eq '"') { $inQuote = -not $inQuote; continue }
                if (-not $inQuote -and [char]::IsWhiteSpace($ch)) {
                    if ($sb.Length -gt 0) { $args += $sb.ToString(); $sb.Clear() | Out-Null }
                    continue
                }
                $null = $sb.Append($ch)
            }
            if ($sb.Length -gt 0) { $args += $sb.ToString() }
            return $args
        }

        $raw = ($cmd -replace '^/','').Trim()
        $parts = @(_SplitArgs $raw)
        if ($parts.Count -gt 0 -and -not $alreadyVerb) {
            $name = $parts[0].ToLowerInvariant()
            $restCmd = $null
            if($name -in 'broadcast','kickplayer','banplayer','unbanplayer' -and
               ($parts.Count -lt 2 -or $raw -match '^\S+\s+""' -or ($raw.Split('"').Length % 2) -eq 0)){
                return @{Success=$false;Message='Missing or incomplete Palworld command argument.'}
            }

            switch ($name) {
                'save'        { $restCmd = 'POST /v1/api/save' }
                'info'        { $restCmd = 'GET /v1/api/info' }
                'showplayers' { $restCmd = 'GET /v1/api/players' }
                'players'     { $restCmd = 'GET /v1/api/players' }
                'settings'    { $restCmd = 'GET /v1/api/settings' }
                'metrics'     { $restCmd = 'GET /v1/api/metrics' }
                'stop'        { $restCmd = 'POST /v1/api/stop' }
                'doexit'      { $restCmd = 'POST /v1/api/stop' }
                'shutdown' {
                    $wait = 30
                    $msg = 'Server shutting down'
                    if ($parts.Count -ge 2 -and [int]::TryParse($parts[1], [ref]$null)) {
                        $wait = [int]$parts[1]
                        if ($parts.Count -ge 3) { $msg = ($parts[2..($parts.Count-1)] -join ' ') }
                    } elseif ($parts.Count -ge 2) {
                        $msg = ($parts[1..($parts.Count-1)] -join ' ')
                    }
                    $body = @{ waittime = $wait; message = $msg } | ConvertTo-Json -Compress -Depth 4
                    $restCmd = "POST /v1/api/shutdown $body"
                }
                'broadcast' {
                    if ($parts.Count -ge 2) {
                        $msg = ($parts[1..($parts.Count-1)] -join ' ')
                        $body = @{ message = $msg } | ConvertTo-Json -Compress -Depth 4
                        $restCmd = "POST /v1/api/announce $body"
                    }
                }
                'kickplayer' {
                    if ($parts.Count -ge 2) {
                        $uid = $parts[1]
                        $msg = if ($parts.Count -ge 3) { ($parts[2..($parts.Count-1)] -join ' ') } else { 'You have been kicked' }
                        $body = @{ userid = $uid; message = $msg } | ConvertTo-Json -Compress -Depth 4
                        $restCmd = "POST /v1/api/kick $body"
                    }
                }
                'banplayer' {
                    if ($parts.Count -ge 2) {
                        $uid = $parts[1]
                        $msg = if ($parts.Count -ge 3) { ($parts[2..($parts.Count-1)] -join ' ') } else { 'You have been banned' }
                        $body = @{ userid = $uid; message = $msg } | ConvertTo-Json -Compress -Depth 4
                        $restCmd = "POST /v1/api/ban $body"
                    }
                }
                'unbanplayer' {
                    if ($parts.Count -ge 2) {
                        $uid = $parts[1]
                        $body = @{ userid = $uid } | ConvertTo-Json -Compress -Depth 4
                        $restCmd = "POST /v1/api/unban $body"
                    }
                }
            }

            if ($restCmd) {
                $cmd = $restCmd
                $ForceRest = $true
                if ($VerboseDebug) { $debug.Add("palworld: mapped $name -> REST $cmd") | Out-Null }
            }
        }
    }

    # Allow explicit REST prefix in command text
    if ($cmd -match '^(?i)rest\s*[:\s]\s*(.+)$') {
        $cmd = $Matches[1].Trim()
        $ForceRest = $true
    }

    # Allow explicit Satisfactory API prefix
    if ($cmd -match '^(?i)api\s*[:\s]\s*(.+)$') {
        $cmd = $Matches[1].Trim()
        $ForceSatisfactoryApi = $true
    }

    if(($ForceRest -and $ForceSatisfactoryApi) -or
       ($ForceRest -and !(_TestProfileGame $profile Palworld)) -or
       ($ForceSatisfactoryApi -and !(_TestProfileGame $profile Satisfactory))){
        return @{Success=$false;Message='Select one transport configured for this game.'}
    }
    if ($ForceRest) {
        $apiPreparation=New-EccApiOutcome rest_command GET
        try{
        if($OperationContext){$OperationContext.TraceDecision('command-route-rest',1)}
        $restHost = if ($null -ne $profile.RestHost)     { $profile.RestHost }     else { '127.0.0.1' }
        $restPort = if ($null -ne $profile.RestPort)     { [int]$profile.RestPort } else { 8212 }
        $restPass = if ($null -ne $profile.RestPassword) { $profile.RestPassword } else { '' }

        if ($restPort -le 0) {
            $apiPreparation.Outcome='refused';$apiPreparation.Phase='prepare';Complete-EccApiOutcome $apiPreparation $state
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] REST port not configured for $($profile.GameName)."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }

        $method = 'GET'
        $endpoint = $cmd
        $bodyObj = $null
        $apiPreparation.Preparation='no_body'

        if ($cmd -match '^(GET|POST)\s+(\S+)(?:\s+(.+))?$') {
            $method = $Matches[1].ToUpper()
            $apiPreparation.Requested=Get-EccApiMethod $method
            $endpoint = $Matches[2]
            $bodyText = $Matches[3]
            if ($method -eq 'POST' -and -not [string]::IsNullOrWhiteSpace($bodyText)) {
                $rawBody = $bodyText.Trim()
                $apiCommandParseErrors=@()
                try {
                    $bodyObj = $rawBody | ConvertFrom-Json -ErrorVariable apiCommandParseErrors
                    $apiPreparation.Preparation=if($apiCommandParseErrors.Count){'null_fallback'}else{'json_input'}
                } catch {
                    $bodyObj = $rawBody
                    $apiPreparation.Preparation='raw_fallback'
                }
            }
        }

        # Palworld: normalize endpoint/method (REST is case-sensitive)
        if (_TestProfileGame -Profile $profile -KnownGame 'Palworld') {
            # Normalize leading / and lowercase known v1 endpoints
            if ($endpoint -match '^/v1/api/') {
                $endpoint = $endpoint.ToLowerInvariant()
            } elseif ($endpoint -match '^/') {
                $endpoint = $endpoint.ToLowerInvariant()
            } else {
                $endpoint = $endpoint.ToLowerInvariant()
            }

            # Enforce correct method for POST-only endpoints
            if ($endpoint -match '^/v1/api/(save|shutdown|stop|announce|kick|ban|unban)$') {
                $method = 'POST'
            }
        }

        # Allow full URL in command text (e.g., POST http://localhost:8212/v1/api/save)
        $explicitUrl = $null
        if ($endpoint -match '^(?i)https?://') {
            try { $explicitUrl = [System.Uri]$endpoint } catch { $explicitUrl = $null }
            if ($explicitUrl) {
                $savedScheme=if($profile.RestProtocol){$profile.RestProtocol}else{'http'}
                if($explicitUrl.Host -ne $restHost -or $explicitUrl.Port -ne $restPort -or $explicitUrl.UserInfo -or
                   $explicitUrl.Scheme -ne $savedScheme){
                    $apiPreparation.Outcome='refused';Complete-EccApiOutcome $apiPreparation $state
                    return @{Success=$false;Message='Use the REST address saved for the selected profile.'}
                }
                $endpoint = $explicitUrl.AbsolutePath
                if ($explicitUrl.Query) { $endpoint = "$endpoint$($explicitUrl.Query)" }
            }
        }

        if (-not $endpoint.StartsWith('/')) {
            $apiPreparation.Outcome='refused';Complete-EccApiOutcome $apiPreparation $state
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] REST endpoint must start with '/'. Example: /v1/api/players"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }

        # Palworld REST API lives under /v1/api. Auto-prefix if missing.
        if ((_TestProfileGame -Profile $profile -KnownGame 'Palworld') -and $endpoint -notmatch '^/v1/api/') {
            $endpoint = "/v1/api$endpoint"
            if ($VerboseDebug) { $debug.Add("endpoint normalized: $endpoint") | Out-Null }
        }
        if (_TestProfileGame -Profile $profile -KnownGame 'Palworld') {
            $endpoint = $endpoint.ToLowerInvariant()
            if ($endpoint -match '^/v1/api/(save|shutdown|stop|announce|kick|ban|unban)$') { $method = 'POST' }
        }

        _Log "[$($profile.GameName)] REST (UI) -> $restHost`:$restPort $method $endpoint" -Level DEBUG
        if ($VerboseDebug) {
            $debug.Add("transport: REST") | Out-Null
            $debug.Add("host: $restHost") | Out-Null
            $debug.Add("port: $restPort") | Out-Null
            $debug.Add("method: $method") | Out-Null
            $debug.Add("endpoint: $endpoint") | Out-Null
        }

        if($OperationContext){$OperationContext.TraceDecision('command-attempt-rest',1)}
        $apiPreparation.Effective=Get-EccApiMethod $method;$apiPreparation.Outcome='prepared';$apiPreparation.Phase='complete'
        Complete-EccApiOutcome $apiPreparation $state
        & $assertTarget -BeforeSend
        $restResult = Invoke-PalworldRestRequest `
            -RestHost $restHost `
            -Port $restPort `
            -Password $restPass `
            -Endpoint $endpoint `
            -Method $method `
            -Profile $profile `
            -Body $bodyObj `
            -DiagnosticRequestId ([guid]$apiPreparation.Id) `
            -RetryAlt:$false -ReturnMeta:($VerboseDebug -or $true) -DesktopLocal:$DesktopLocal
        & $assertTarget

        if ($restResult -and $restResult.Success) {
            if ($VerboseDebug) {
                $debug.Add("=== REST API REQUEST ===") | Out-Null
                $debug.Add("Method      : $($restResult.Method)") | Out-Null
                $debug.Add("URL         : $($restResult.Url)") | Out-Null
                $debug.Add("Auth        : $($restResult.AuthUsed)") | Out-Null
                $bodySent = if ($restResult.BodySent) { "$($restResult.BodySent)" } else { '' }
                if ($bodySent.Length -gt 400) { $bodySent = $bodySent.Substring(0, 400) + '...' }
                $debug.Add("Body        : $bodySent") | Out-Null
                $debug.Add("=======================") | Out-Null
                $debug.Add("=== REST API RESPONSE ===") | Out-Null
                $debug.Add("Status      : $($restResult.Status)") | Out-Null
                $bodyTrim = if ($restResult.Body) { "$($restResult.Body)" } else { '' }
                if ($bodyTrim.Length -gt 400) { $bodyTrim = $bodyTrim.Substring(0, 400) + '...' }
                $debug.Add("Response    : $bodyTrim") | Out-Null
                $debug.Add("========================") | Out-Null
            }
            # Push REST summary into game log queue (so it shows in server log tab)
            try {
                if (!$DesktopLocal -and $state -and $state.ContainsKey('GameLogQueue')) {
                    $line = "[REST] $($restResult.Method) $($restResult.Url) -> $($restResult.Status)"
                    if ($restResult.Body) {
                        $bodyLine = "$($restResult.Body)"
                        if ($bodyLine.Length -gt 300) { $bodyLine = $bodyLine.Substring(0,300) + '...' }
                        $line = "$line | $bodyLine"
                    }
                    $state.GameLogQueue.Enqueue([pscustomobject]@{ Prefix = $prefix; Line = $line; Path = ''; Session=(Get-EccUiEventSession $state $prefix) })
                }
            } catch { }
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[REST] $($profile.GameName): OK"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
        if ($VerboseDebug -and $restResult) {
            $debug.Add("=== REST API REQUEST ===") | Out-Null
            $debug.Add("Method      : $($restResult.Method)") | Out-Null
            $debug.Add("URL         : $($restResult.Url)") | Out-Null
            $debug.Add("Auth        : $($restResult.AuthUsed)") | Out-Null
            $bodySent = if ($restResult.BodySent) { "$($restResult.BodySent)" } else { '' }
            if ($bodySent.Length -gt 400) { $bodySent = $bodySent.Substring(0, 400) + '...' }
            $debug.Add("Body        : $bodySent") | Out-Null
            $debug.Add("=======================") | Out-Null
            $debug.Add("=== REST API RESPONSE ===") | Out-Null
            $debug.Add("Status      : $($restResult.Status)") | Out-Null
            $bodyTrim = if ($restResult.Body) { "$($restResult.Body)" } else { '' }
            if ($bodyTrim.Length -gt 400) { $bodyTrim = $bodyTrim.Substring(0, 400) + '...' }
            $debug.Add("Response    : $bodyTrim") | Out-Null
            if ($restResult.Error) { $debug.Add("Error       : $($restResult.Error)") | Out-Null }
            $debug.Add("========================") | Out-Null
        }
        # Push REST failure into game log queue
        try {
            if (!$DesktopLocal -and $state -and $state.ContainsKey('GameLogQueue')) {
                $line = "[REST][ERROR] $($profile.GameName): $($restResult.Status) $($restResult.Error)"
                $state.GameLogQueue.Enqueue([pscustomobject]@{ Prefix = $prefix; Line = $line; Path = ''; Session=(Get-EccUiEventSession $state $prefix) })
            }
        } catch { }
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        return $( $__eccDiagResult11 = @{ Success = $false; FailureKind = (Get-EccCommandFailure $restResult); Message = "[ERROR] REST command failed for $($profile.GameName)."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }catch{if(-not $apiPreparation.Complete){$apiPreparation.Outcome='threw';$apiPreparation.FailurePhase='prepare';$apiPreparation.Failure=Get-EccHttpFailureKind $_};throw}
        finally{Complete-EccApiOutcome $apiPreparation $state}
    }

    if ($ForceSatisfactoryApi) {
        $apiPreparation=New-EccApiOutcome api_command POST
        $apiPreparation.Effective='POST';$apiPreparation.Preparation='no_body'
        try{
        if($OperationContext){$OperationContext.TraceDecision('command-route-api',1)}
        $sfHost  = if ($null -ne $profile.SatisfactoryApiHost) { $profile.SatisfactoryApiHost } else { '127.0.0.1' }
        $sfPort  = if ($null -ne $profile.SatisfactoryApiPort) { [int]$profile.SatisfactoryApiPort } else { 7777 }
        $sfToken = if ($null -ne $profile.SatisfactoryApiToken) { $profile.SatisfactoryApiToken } else { '' }

        if (-not $sfPort -or $sfPort -le 0) {
            $apiPreparation.Outcome='refused';Complete-EccApiOutcome $apiPreparation $state
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Satisfactory API port not configured."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }

        $func = $null
        $data = $null

        if ($cmd -match '^([A-Za-z0-9_.]+)(?:\s+(.+))?$') {
            $func = $Matches[1]
            $rest = $Matches[2]
            if (-not [string]::IsNullOrWhiteSpace($rest)) {
                $raw = $rest.Trim()
                # If JSON provided, parse it. Otherwise treat as SaveGame name.
                if (($raw.StartsWith('{') -and $raw.EndsWith('}')) -or
                    ($func -in 'SaveGame','server.SaveGame' -and $raw.StartsWith('{'))) {
                    $apiCommandParseErrors=@()
                    try { $data = $raw | ConvertFrom-Json -ErrorVariable apiCommandParseErrors;$apiPreparation.Preparation=if($apiCommandParseErrors.Count){'null_fallback'}else{'json_input'} } catch { $data = $null;$apiPreparation.Preparation='null_fallback' }
                } elseif ($func -in 'SaveGame','server.SaveGame') {
                    $data = @{ SaveName = $raw }
                    $apiPreparation.Preparation='named_argument'
                }else{$apiPreparation.Preparation='ignored_argument'}
            }
        }

        # Normalize legacy/console-style "server.SaveGame" -> "SaveGame"
        if ($func -and $func -match '^(?i)server\.(.+)$') {
            $func = $Matches[1]
        }

        if (-not $func) {
            $apiPreparation.Outcome='refused';Complete-EccApiOutcome $apiPreparation $state
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] API function missing. Example: SaveGame or QueryServerState"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }

        if ($func -eq 'SaveGame') {
            if ($apiPreparation.Preparation -eq 'null_fallback' -or $data.SaveName -isnot [string] -or [string]::IsNullOrWhiteSpace($data.SaveName) -or $data.SaveName -match '<saveName>') {
                $apiPreparation.Outcome='refused';Complete-EccApiOutcome $apiPreparation $state
                return $( $__eccDiagResult11 = @{ Success = $false; Message = '[ERROR] No save sent. Use SaveGame followed by a save name you choose.'; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
            }
            # Pass only the operator's chosen name. JSON input arrives as a PSCustomObject.
            $data = @{ SaveName = $data.SaveName }
        }

        _Log "[$($profile.GameName)] SF API (UI) -> $func" -Level DEBUG
        if ($VerboseDebug) {
            $debug.Add("transport: SatisfactoryApi") | Out-Null
            $debug.Add("host: $sfHost") | Out-Null
            $debug.Add("port: $sfPort") | Out-Null
            $debug.Add("function: $func") | Out-Null
        }

        if($OperationContext){$OperationContext.TraceDecision('command-attempt-api',1)}
        $apiPreparation.FunctionKind=if($func -eq 'QueryServerState'){'state_query'}else{'other'};$apiPreparation.Outcome='prepared';$apiPreparation.Phase='complete'
        Complete-EccApiOutcome $apiPreparation $state
        & $assertTarget -BeforeSend
        $r = Invoke-SatisfactoryApiRequest -Host $sfHost -Port $sfPort -Token $sfToken -Function $func -Data $data -DiagnosticRequestId ([guid]$apiPreparation.Id) -DesktopLocal:$DesktopLocal
        & $assertTarget
        if ($r.Success) {
            if ($VerboseDebug) {
                if ($r.Status) { $debug.Add("status: $($r.Status)") | Out-Null }
                if ($r.Raw) {
                    $raw = $r.Raw
                    if ($raw.Length -gt 400) { $raw = $raw.Substring(0, 400) + '...' }
                    $debug.Add("body: $raw") | Out-Null
                }
            }
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            if ($func -eq 'QueryServerState') {
                $players = 0
                $sessionName = 'Unknown'
                try { $players     = [int]$r.Data.serverGameState.numConnectedPlayers } catch { }
                try { $sessionName = $r.Data.serverGameState.activeSessionName        } catch { }
                return $( $__eccDiagResult11 = @{ Success = $true; Message = "[API] $($profile.GameName): Players=$players Session=$sessionName"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
            }
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[API] $($profile.GameName): $func OK"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }

        $hint = if ([string]::IsNullOrWhiteSpace($sfToken)) { " (Token missing?)" } else { "" }
        if ($VerboseDebug) {
            if ($r.Status) { $debug.Add("status: $($r.Status)") | Out-Null }
            if ($r.Raw) {
                $raw = $r.Raw
                if ($raw.Length -gt 400) { $raw = $raw.Substring(0, 400) + '...' }
                $debug.Add("body: $raw") | Out-Null
            }
            if ($r.Error) { $debug.Add("error: $($r.Error)") | Out-Null }
        }
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        return $( $__eccDiagResult11 = @{ Success = $false; FailureKind = (Get-EccCommandFailure $r); Message = "[ERROR] Satisfactory API failed: $($r.Error)$hint"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }catch{if(-not $apiPreparation.Complete){$apiPreparation.Outcome='threw';$apiPreparation.FailurePhase='prepare';$apiPreparation.Failure=Get-EccHttpFailureKind $_};throw}
        finally{Complete-EccApiOutcome $apiPreparation $state}
    }

    # Prefer Telnet if configured (7 Days to Die)
    $telnetHost = if ($null -ne $profile.TelnetHost)     { $profile.TelnetHost }     else { '127.0.0.1' }
    $telnetPort = if ($null -ne $profile.TelnetPort)     { [int]$profile.TelnetPort } else { 8081 }
    $telnetPass = if ($null -ne $profile.TelnetPassword) { $profile.TelnetPassword } else { '' }

    if(!$selectedProtocol -and ![string]::IsNullOrWhiteSpace($telnetPass) -and ![string]::IsNullOrWhiteSpace($profile.RconPassword)){
        return @{Success=$false;Message='Choose one command connection for the selected profile.'}
    }
    if ((!$selectedProtocol -or $selectedProtocol -eq 'Telnet') -and -not [string]::IsNullOrWhiteSpace($telnetPass) -and $telnetPort -gt 0) {
        if($OperationContext){$OperationContext.TraceDecision('command-route-telnet',1)}
        _Log "[$($profile.GameName)] Telnet (UI) -> ${telnetHost}:${telnetPort} commandCharacters=$($cmd.Length); text withheld" -Level DEBUG
        if ($VerboseDebug) {
            $debug.Add("transport: Telnet") | Out-Null
            $debug.Add("host: $telnetHost") | Out-Null
            $debug.Add("port: $telnetPort") | Out-Null
            $debug.Add("cmd: $cmd") | Out-Null
        }

        if($OperationContext){$OperationContext.TraceDecision('command-attempt-telnet',1)}
        & $assertTarget -BeforeSend
        $t = Invoke-TelnetCommand -Host $telnetHost -Port $telnetPort -Password $telnetPass -Command $cmd -CaptureDebug:($VerboseDebug -eq $true) -RequireLogin
        & $assertTarget
        if ($t.Success) {
            $resp = if ($t.Response) { $t.Response } else { 'command sent' }
            if ($VerboseDebug -and $t.Debug) {
                foreach ($d in $t.Debug) { $debug.Add([string]$d) | Out-Null }
            }
            # Push telnet response lines into the game log queue so they appear in the server log tab
            try {
                if (!$DesktopLocal -and $state -and $state.ContainsKey('GameLogQueue') -and $t.Response) {
                    $lines = ($t.Response -split "(`r`n|`n|`r)")
                    foreach ($ln in $lines) {
                        if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                        $state.GameLogQueue.Enqueue(
                            [pscustomobject]@{
                                Prefix = $prefix
                                Line   = "[TELNET] $ln"
                                Path   = ''
                                Session = Get-EccUiEventSession $state $prefix
                            }
                        )
                    }
                }
            } catch { }
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[TELNET] $($profile.GameName): $resp`nResponse completeness and game acknowledgement unverified."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
        if ($VerboseDebug -and $t.Debug) {
            foreach ($d in $t.Debug) { $debug.Add([string]$d) | Out-Null }
        }
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        return $( $__eccDiagResult11 = @{ Success = $false; FailureKind = (Get-EccCommandFailure $t); Message = "[ERROR] Telnet failed for $($profile.GameName): $($t.Error)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    # Minecraft console commands behave more reliably over stdin than ad-hoc RCON.
    # Keep explicit RCON command definitions intact, but prefer stdin for freeform UI text.
    if($selectedProtocol -in 'Telnet','REST','HTTPS API','Disabled' -or (!$selectedProtocol -and $telnetPass)){
        return @{Success=$false;Message='No supported command for the selected transport.'}
    }
    if ($selectedProtocol -ne 'RCON' -and (_TestProfileGame -Profile $profile -KnownGame 'Minecraft')) {
        if($OperationContext){$OperationContext.TraceDecision('command-route-stdin-preferred',1)}
        if ($VerboseDebug) {
            $debug.Add("transport: STDIN (minecraft preferred)") | Out-Null
            $debug.Add("cmd: $cmd") | Out-Null
        }
        if($OperationContext){$OperationContext.TraceDecision('command-attempt-stdin',1)}
        & $assertTarget -BeforeSend
        $stdinResult = Send-ServerStdin -Prefix $prefix -Command $cmd -ReturnDetail:($VerboseDebug -eq $true) -OwnedOnly:$DesktopLocal -ExpectedEntry $selectedEntry
        & $assertTarget
        if ($stdinResult -is [System.Collections.IDictionary]) {
            if ($VerboseDebug) {
                $debug.Add("stdin method: $($stdinResult.Method)") | Out-Null
                if ($stdinResult.ProcessName) { $debug.Add("process: $($stdinResult.ProcessName)") | Out-Null }
                if ($stdinResult.TargetPid -and [int]$stdinResult.TargetPid -gt 0) { $debug.Add("pid: $($stdinResult.TargetPid)") | Out-Null }
                if ($stdinResult.Error) { $debug.Add("stdin error: $($stdinResult.Error)") | Out-Null }
            }
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            if ($stdinResult.Success) {
                return $( $__eccDiagResult11 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): input call completed; server acknowledgement unconfirmed"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
            }
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Failed to send command to $($profile.GameName)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        } else {
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            if ($stdinResult) {
                return $( $__eccDiagResult11 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): input call completed; server acknowledgement unconfirmed"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
            }
            return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Failed to send command to $($profile.GameName)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
    }

    # Next, try RCON if configured (Palworld, etc.)
    $rconHost = if ($null -ne $profile.RconHost)     { $profile.RconHost }     else { '127.0.0.1' }
    $rconPort = if ($null -ne $profile.RconPort)     { [int]$profile.RconPort } else { 25575 }
    $rconPass = if ($null -ne $profile.RconPassword) { $profile.RconPassword } else { '' }

    if ($selectedProtocol -ne 'Console' -and -not [string]::IsNullOrWhiteSpace($rconPass) -and $rconPort -gt 0) {
        if($OperationContext){$OperationContext.TraceDecision('command-route-rcon',1)}
        _Log "[$($profile.GameName)] RCON (UI) -> ${rconHost}:${rconPort} commandCharacters=$($cmd.Length); text withheld" -Level DEBUG
        if ($VerboseDebug) {
            $debug.Add("transport: RCON") | Out-Null
            $debug.Add("host: $rconHost") | Out-Null
            $debug.Add("port: $rconPort") | Out-Null
            $debug.Add("cmd: $cmd") | Out-Null
        }
        if($OperationContext){$OperationContext.TraceDecision('command-attempt-rcon',1)}
        & $assertTarget -BeforeSend
        $r = Invoke-RconCommand -Host $rconHost -Port $rconPort -Password $rconPass -Command $cmd -CaptureDebug:($VerboseDebug -eq $true) -RequireLogin
        & $assertTarget
        if($r.Success -and (!$r.Evidence.responseFrames -or $r.Evidence.invalidFrames -or $r.Evidence.responseEnd -in 'deadline','read_error')){
            return @{Success=$false;FailureKind=(Get-EccCommandFailure $r);Message='RCON response unconfirmed.'}
        }
        if ($r.Success) {
            $resp = if ($r.Response) { $r.Response } else { 'command sent' }
            if ($VerboseDebug -and $r.Debug) {
                foreach ($d in $r.Debug) { $debug.Add([string]$d) | Out-Null }
            }
            $sw.Stop()
            if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[RCON] $($profile.GameName): $resp`nResponse completeness and game acknowledgement unverified."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
        if ($VerboseDebug -and $r.Debug) {
            foreach ($d in $r.Debug) { $debug.Add([string]$d) | Out-Null }
        }
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        return $( $__eccDiagResult11 = @{ Success = $false; FailureKind = (Get-EccCommandFailure $r); Message = "[ERROR] RCON failed for $($profile.GameName): $($r.Error)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

    # Fallback: stdin (best for local console)
    if ($VerboseDebug) {
        $debug.Add("transport: STDIN") | Out-Null
        $debug.Add("cmd: $cmd") | Out-Null
    }
    if($OperationContext){$OperationContext.TraceDecision('command-route-stdin',1);$OperationContext.TraceDecision('command-attempt-stdin',1)}
    if($selectedProtocol -eq 'RCON' -or (!$selectedProtocol -and $rconPass)){return @{Success=$false;Message='RCON unavailable for the selected profile.'}}
    & $assertTarget -BeforeSend
    $stdinResult = Send-ServerStdin -Prefix $prefix -Command $cmd -ReturnDetail:($VerboseDebug -eq $true) -OwnedOnly:$DesktopLocal -ExpectedEntry $selectedEntry
    & $assertTarget
    if ($stdinResult -is [System.Collections.IDictionary]) {
        if ($VerboseDebug) {
            $debug.Add("stdin method: $($stdinResult.Method)") | Out-Null
            if ($stdinResult.ProcessName) { $debug.Add("process: $($stdinResult.ProcessName)") | Out-Null }
            if ($stdinResult.TargetPid -and [int]$stdinResult.TargetPid -gt 0) { $debug.Add("pid: $($stdinResult.TargetPid)") | Out-Null }
            if ($stdinResult.Error) { $debug.Add("stdin error: $($stdinResult.Error)") | Out-Null }
        }
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        if ($stdinResult.Success) {
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): input call completed; server acknowledgement unconfirmed"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Failed to send command to $($profile.GameName)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    } else {
        $sw.Stop()
        if ($VerboseDebug) { $debug.Add("duration_ms: $($sw.ElapsedMilliseconds)") | Out-Null }
        if ($stdinResult) {
            return $( $__eccDiagResult11 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): input call completed; server acknowledgement unconfirmed"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
        }
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Failed to send command to $($profile.GameName)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }
    }
    catch {
        try { _Log "[Invoke-ServerCommandText] Command delivery unconfirmed." -Level ERROR } catch { }
        return $( $__eccDiagResult11 = @{ Success = $false; Message = "[ERROR] Delivery unconfirmed. Check server output before retrying."; Debug = @() }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan11, $__eccDiagResult11); $__eccDiagResult11 )
    }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan11, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($OperationContext){
                $OperationContext.TraceDecision($(if($__eccDiagResult11 -and $__eccDiagResult11.Success){'command-transport-success'}else{'command-transport-failed'}),1)
                $OperationContext.TraceDecision('command-transport-ms',$commandTransportClock.ElapsedMilliseconds)
            }
            [Ecc.Diagnostics]::End($__eccDiagSpan11)
        }
    }

# -----------------------------------------------------------------------------
#  TRANSPORT TEST HELPERS (no side effects where possible)
# -----------------------------------------------------------------------------
function Test-TelnetConnection {
    param(
        [string]$Prefix,
        [int]$TimeoutMs = 5000,
        [switch]$VerboseDebug,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan12 = [Ecc.Diagnostics]::Begin('function:Test-TelnetConnection', 'ServerManager.psm1:9702', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        $probeClock=[Diagnostics.Stopwatch]::StartNew();$__eccDiagResult12=$null
        if($OperationContext){$OperationContext.TraceDecision('probe-telnet-start',1)}
        try {
        $prefix = $Prefix.ToUpper()
    $state  = if ($null -ne $SharedState) { $SharedState } else { $script:State }
    $debug = New-Object 'System.Collections.Generic.List[string]'

    if (-not $state -or -not $state.ContainsKey('Profiles') -or -not $state.Profiles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-profile-missing',1)}
        return $( $__eccDiagResult12 = @{ Success = $false; Message = "[ERROR] Profile '$prefix' not found"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan12, $__eccDiagResult12); $__eccDiagResult12 )
    }

    $profile = $state.Profiles[$prefix]
    $status = Get-ServerStatus -Prefix $prefix
    if ($status.RunningKnown -eq $false -or -not $status.Running) {
        if($OperationContext){$OperationContext.TraceDecision('probe-offline',1)}
        return $( $__eccDiagResult12 = @{ Success = $false; Message = (_GetDiscoveryUnavailableMessage $status $profile); Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan12, $__eccDiagResult12); $__eccDiagResult12 )
    }

    $telnetHost = if ($null -ne $profile.TelnetHost)     { $profile.TelnetHost }     else { '127.0.0.1' }
    $telnetPort = if ($null -ne $profile.TelnetPort)     { [int]$profile.TelnetPort } else { 8081 }
    $telnetPass = if ($null -ne $profile.TelnetPassword) { $profile.TelnetPassword } else { '' }

    if ([string]::IsNullOrWhiteSpace($telnetPass)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-config-refused',1)}
        return $( $__eccDiagResult12 = @{ Success = $false; Message = "[ERROR] TelnetPassword not set for $($profile.GameName)."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan12, $__eccDiagResult12); $__eccDiagResult12 )
    }

    # Use a safe, read-only command for telnet test
    $testCmd = 'version'
    if ($VerboseDebug) {
        $debug.Add("transport: Telnet") | Out-Null
        $debug.Add("host: $telnetHost") | Out-Null
        $debug.Add("port: $telnetPort") | Out-Null
        $debug.Add("cmd: $testCmd") | Out-Null
    }

    if($OperationContext){$OperationContext.TraceDecision('command-attempt-telnet',1)}
    $t = Invoke-TelnetCommand -Host $telnetHost -Port $telnetPort -Password $telnetPass -Command $testCmd -TimeoutMs $TimeoutMs -CaptureDebug:($VerboseDebug -eq $true)
    if ($VerboseDebug -and $t.Debug) {
        foreach ($d in $t.Debug) { $debug.Add([string]$d) | Out-Null }
    }
    if ($t.Success) {
        return $( $__eccDiagResult12 = @{ Success = $true; Message = "[TELNET] $($profile.GameName): adapter returned; response completeness and game readiness unverified"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan12, $__eccDiagResult12); $__eccDiagResult12 )
    }
    return $( $__eccDiagResult12 = @{ Success = $false; Message = "[ERROR] Telnet test failed for $($profile.GameName): $($t.Error)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan12, $__eccDiagResult12); $__eccDiagResult12 )

        } catch {
            if($OperationContext){$OperationContext.TraceDecision('probe-threw',1)}
            [Ecc.Diagnostics]::Error($__eccDiagSpan12, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($OperationContext){$OperationContext.TraceDecision($(if($__eccDiagResult12 -and $__eccDiagResult12.Success){'probe-success'}else{'probe-failed'}),1);$OperationContext.TraceDecision('probe-ms',$probeClock.ElapsedMilliseconds)}
            [Ecc.Diagnostics]::End($__eccDiagSpan12)
        }
    }

function Test-RconConnection {
    param(
        [string]$Prefix,
        [int]$TimeoutMs = 5000,
        [switch]$VerboseDebug,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan13 = [Ecc.Diagnostics]::Begin('function:Test-RconConnection', 'ServerManager.psm1:9760', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        $probeClock=[Diagnostics.Stopwatch]::StartNew();$__eccDiagResult13=$null
        if($OperationContext){$OperationContext.TraceDecision('probe-rcon-start',1)}
        try {
        $prefix = $Prefix.ToUpper()
    $state  = if ($null -ne $SharedState) { $SharedState } else { $script:State }
    $debug = New-Object 'System.Collections.Generic.List[string]'

    if (-not $state -or -not $state.ContainsKey('Profiles') -or -not $state.Profiles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-profile-missing',1)}
        return $( $__eccDiagResult13 = @{ Success = $false; Message = "[ERROR] Profile '$prefix' not found"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan13, $__eccDiagResult13); $__eccDiagResult13 )
    }

    $profile = $state.Profiles[$prefix]
    $status = Get-ServerStatus -Prefix $prefix
    if ($status.RunningKnown -eq $false -or -not $status.Running) {
        if($OperationContext){$OperationContext.TraceDecision('probe-offline',1)}
        return $( $__eccDiagResult13 = @{ Success = $false; Message = (_GetDiscoveryUnavailableMessage $status $profile); Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan13, $__eccDiagResult13); $__eccDiagResult13 )
    }

    $rconHost = if ($null -ne $profile.RconHost)     { $profile.RconHost }     else { '127.0.0.1' }
    $rconPort = if ($null -ne $profile.RconPort)     { [int]$profile.RconPort } else { 25575 }
    $rconPass = if ($null -ne $profile.RconPassword) { $profile.RconPassword } else { '' }

    if ([string]::IsNullOrWhiteSpace($rconPass)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-config-refused',1)}
        return $( $__eccDiagResult13 = @{ Success = $false; Message = "[ERROR] RCON password not set for $($profile.GameName)."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan13, $__eccDiagResult13); $__eccDiagResult13 )
    }

    $testCmd = if (_TestProfileGame -Profile $profile -KnownGame 'Palworld') { 'Info' } else { 'help' }
    if ($VerboseDebug) {
        $debug.Add("transport: RCON") | Out-Null
        $debug.Add("host: $rconHost") | Out-Null
        $debug.Add("port: $rconPort") | Out-Null
        $debug.Add("cmd: $testCmd") | Out-Null
    }

    if($OperationContext){$OperationContext.TraceDecision('command-attempt-rcon',1)}
    $r = Invoke-RconCommand -Host $rconHost -Port $rconPort -Password $rconPass -Command $testCmd -TimeoutMs $TimeoutMs -CaptureDebug:($VerboseDebug -eq $true)
    if ($VerboseDebug -and $r.Debug) {
        foreach ($d in $r.Debug) { $debug.Add([string]$d) | Out-Null }
    }
    if ($r.Success) {
        return $( $__eccDiagResult13 = @{ Success = $true; Message = "[RCON] $($profile.GameName): adapter returned; response completeness and game readiness unverified"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan13, $__eccDiagResult13); $__eccDiagResult13 )
    }
    return $( $__eccDiagResult13 = @{ Success = $false; Message = "[ERROR] RCON test failed for $($profile.GameName): $($r.Error)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan13, $__eccDiagResult13); $__eccDiagResult13 )

        } catch {
            if($OperationContext){$OperationContext.TraceDecision('probe-threw',1)}
            [Ecc.Diagnostics]::Error($__eccDiagSpan13, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($OperationContext){$OperationContext.TraceDecision($(if($__eccDiagResult13 -and $__eccDiagResult13.Success){'probe-success'}else{'probe-failed'}),1);$OperationContext.TraceDecision('probe-ms',$probeClock.ElapsedMilliseconds)}
            [Ecc.Diagnostics]::End($__eccDiagSpan13)
        }
    }

function Test-SatisfactoryApiConnection {
    param(
        [string]$Prefix,
        [int]$TimeoutMs = 8000,
        [switch]$VerboseDebug,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan14 = [Ecc.Diagnostics]::Begin('function:Test-SatisfactoryApiConnection', 'ServerManager.psm1:9817', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        $probeClock=[Diagnostics.Stopwatch]::StartNew();$__eccDiagResult14=$null
        if($OperationContext){$OperationContext.TraceDecision('probe-api-start',1)}
        try {
        $prefix = $Prefix.ToUpper()
    $state  = if ($null -ne $SharedState) { $SharedState } else { $script:State }
    $debug = New-Object 'System.Collections.Generic.List[string]'

    if (-not $state -or -not $state.ContainsKey('Profiles') -or -not $state.Profiles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-profile-missing',1)}
        return $( $__eccDiagResult14 = @{ Success = $false; Message = "[ERROR] Profile '$prefix' not found"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan14, $__eccDiagResult14); $__eccDiagResult14 )
    }

    $profile = $state.Profiles[$prefix]
    $status = Get-ServerStatus -Prefix $prefix
    if ($status.RunningKnown -eq $false -or -not $status.Running) {
        if($OperationContext){$OperationContext.TraceDecision('probe-offline',1)}
        return $( $__eccDiagResult14 = @{ Success = $false; Message = (_GetDiscoveryUnavailableMessage $status $profile); Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan14, $__eccDiagResult14); $__eccDiagResult14 )
    }

    $sfHost  = if ($null -ne $profile.SatisfactoryApiHost) { $profile.SatisfactoryApiHost } else { '127.0.0.1' }
    $sfPort  = if ($null -ne $profile.SatisfactoryApiPort) { [int]$profile.SatisfactoryApiPort } else { 7777 }
    $sfToken = if ($null -ne $profile.SatisfactoryApiToken) { $profile.SatisfactoryApiToken } else { '' }

    if (-not $sfPort -or $sfPort -le 0) {
        if($OperationContext){$OperationContext.TraceDecision('probe-config-refused',1)}
        return $( $__eccDiagResult14 = @{ Success = $false; Message = "[ERROR] Satisfactory API port not configured."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan14, $__eccDiagResult14); $__eccDiagResult14 )
    }

    if ($VerboseDebug) {
        $debug.Add("transport: SatisfactoryApi") | Out-Null
        $debug.Add("host: $sfHost") | Out-Null
        $debug.Add("port: $sfPort") | Out-Null
        $debug.Add("function: QueryServerState") | Out-Null
    }

    if($OperationContext){$OperationContext.TraceDecision('command-attempt-api',1)}
    $r = Invoke-SatisfactoryApiRequest -Host $sfHost -Port $sfPort -Token $sfToken -Function 'QueryServerState' -TimeoutMs $TimeoutMs
    if ($r.Success) {
        return $( $__eccDiagResult14 = @{ Success = $true; Message = "[API] $($profile.GameName): OK"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan14, $__eccDiagResult14); $__eccDiagResult14 )
    }
    return $( $__eccDiagResult14 = @{ Success = $false; Message = "[ERROR] Satisfactory API test failed: $($r.Error)"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan14, $__eccDiagResult14); $__eccDiagResult14 )

        } catch {
            if($OperationContext){$OperationContext.TraceDecision('probe-threw',1)}
            [Ecc.Diagnostics]::Error($__eccDiagSpan14, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($OperationContext){$OperationContext.TraceDecision($(if($__eccDiagResult14 -and $__eccDiagResult14.Success){'probe-success'}else{'probe-failed'}),1);$OperationContext.TraceDecision('probe-ms',$probeClock.ElapsedMilliseconds)}
            [Ecc.Diagnostics]::End($__eccDiagSpan14)
        }
    }

function Test-StdInConnection {
    param(
        [string]$Prefix,
        [switch]$VerboseDebug,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null
    )

    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan15 = [Ecc.Diagnostics]::Begin('function:Test-StdInConnection', 'ServerManager.psm1:9870', $null)
        [Ecc.Diagnostics]::Profile($Prefix)
        $probeClock=[Diagnostics.Stopwatch]::StartNew();$__eccDiagResult15=$null
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-start',1)}
        try {
        $prefix = $Prefix.ToUpper()
    $state  = if ($null -ne $SharedState) { $SharedState } else { $script:State }
    $debug = New-Object 'System.Collections.Generic.List[string]'

    if (-not $state -or -not $state.ContainsKey('Profiles') -or -not $state.Profiles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-profile-missing',1)}
        return $( $__eccDiagResult15 = @{ Success = $false; Message = "[ERROR] Profile '$prefix' not found"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    }

    $profile = $state.Profiles[$prefix]
    $status = Get-ServerStatus -Prefix $prefix
    if ($status.RunningKnown -eq $false -or -not $status.Running) {
        if($OperationContext){$OperationContext.TraceDecision('probe-offline',1)}
        return $( $__eccDiagResult15 = @{ Success = $false; Message = (_GetDiscoveryUnavailableMessage $status $profile); Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    }

    if ($script:State.StdinHandles.ContainsKey($prefix)) {
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-handle-ready',1)}
        if ($VerboseDebug) { $debug.Add("stdin handle: available") | Out-Null }
        return $( $__eccDiagResult15 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): handle registered; input delivery untested"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    }

    $procName = _CoalesceStr $profile.ProcessName ''
    if (-not $procName) {
        if($OperationContext){$OperationContext.TraceDecision('probe-config-refused',1)}
        return $( $__eccDiagResult15 = @{ Success = $false; Message = "[ERROR] No ProcessName configured for stdin fallback."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    }

    try {
        $entry=$state.RunningServers[$prefix]
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-identity-check',1)}
        $identities=@()
        if($entry -and $entry.Pid -and $entry.StartTime){
            $identities+=@{Pid=[int]$entry.Pid;StartedUtc=([datetime]$entry.StartTime).ToUniversalTime().Ticks}
        }
        if($entry -and $entry.StopProcessIdentities){$identities+=@($entry.StopProcessIdentities)}
        $targets = @($identities | ForEach-Object { if(_TestProcessIdentityAlive $_){Get-Process -Id ([int]$_.Pid) -ErrorAction Stop} } | Where-Object ProcessName -EQ $procName)
        if (-not $targets -or $targets.Count -eq 0) {
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-target-missing',1)}
            return $( $__eccDiagResult15 = @{ Success = $false; Message = "[ERROR] Process '$procName' not found for stdin fallback."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
        }
        $target = $targets | Select-Object -First 1
        if ($target.MainWindowHandle -eq [IntPtr]::Zero) {
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-window-missing',1)}
            return $( $__eccDiagResult15 = @{ Success = $false; Message = "[ERROR] Process '$procName' has no main window handle."; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
        }
        if ($VerboseDebug) { $debug.Add("stdin window: ok pid=$($target.Id)") | Out-Null }
        if($OperationContext){$OperationContext.TraceDecision('probe-stdin-window-ready',1)}
        return $( $__eccDiagResult15 = @{ Success = $true; Message = "[STDIN] $($profile.GameName): window located (pid $($target.Id)); input delivery untested"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    } catch {
        return $( $__eccDiagResult15 = @{ Success = $false; Message = "[ERROR] STDIN test failed: $_"; Debug = @($debug) }; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan15, $__eccDiagResult15); $__eccDiagResult15 )
    }

        } catch {
            if($OperationContext){$OperationContext.TraceDecision('probe-threw',1)}
            [Ecc.Diagnostics]::Error($__eccDiagSpan15, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally {
            if($OperationContext){$OperationContext.TraceDecision($(if($__eccDiagResult15 -and $__eccDiagResult15.Success){'probe-success'}else{'probe-failed'}),1);$OperationContext.TraceDecision('probe-ms',$probeClock.ElapsedMilliseconds)}
            [Ecc.Diagnostics]::End($__eccDiagSpan15)
        }
    }

# -----------------------------------------------------------------------------
#  INVOKE PROFILE COMMAND  -  Routes Discord/GUI commands to the right action
#  Lives here in ServerManager so it has direct access to all server functions
# -----------------------------------------------------------------------------
function Invoke-ProfileCommand {
    param([string]$Prefix,[string]$CommandName,[hashtable]$SharedState=$null,[object]$OperationContext=$null,[switch]$DiscordReply,[hashtable]$PlayerRequest)
    $profileCommandClock=[Diagnostics.Stopwatch]::StartNew();$profileCommandResult=$null
    if($OperationContext){$OperationContext.TraceDecision('profile-command-start',1)}
    try{
        $profileCommandResult=_InvokeEccProfileCommandCore -Prefix $Prefix -CommandName $CommandName -SharedState $SharedState -OperationContext $OperationContext -DiscordReply:$DiscordReply -PlayerRequest $PlayerRequest
        if($OperationContext){$OperationContext.TraceDecision($(if($profileCommandResult -and $profileCommandResult.Success){'profile-command-success'}else{'profile-command-failed'}),1)}
        return $profileCommandResult
    }catch{
        if($OperationContext){$OperationContext.TraceDecision('profile-command-threw',1)}
        throw
    }finally{if($OperationContext){$OperationContext.TraceDecision('profile-command-ms',$profileCommandClock.ElapsedMilliseconds)}}
}

function _InvokeEccProfileCommandCore {
    param(
        [string]$Prefix,
        [string]$CommandName,
        [hashtable]$SharedState = $null,
        [object]$OperationContext = $null,
        [switch]$DiscordReply,
        [hashtable]$PlayerRequest
    )

    $prefix = $Prefix.ToUpper()

    # Use passed SharedState or fall back to module-level state
    $state = if ($null -ne $SharedState) { $SharedState } else { $script:State }

    if ($null -eq $state -or -not $state.ContainsKey('Profiles')) {
        if($OperationContext){$OperationContext.TraceDecision('profile-command-missing',1)}
        return @{ Message = "[ERROR] No profiles available"; Success = $false }
    }

    $profiles = $state.Profiles

    if ($null -eq $profiles[$prefix]) {
        if($OperationContext){$OperationContext.TraceDecision('profile-command-missing',1)}
        $available = @($profiles.Keys) -join ', '
        return @{ Message = "[ERROR] Profile '$prefix' not found. Available: $available"; Success = $false }
    }

    $profile = $profiles[$prefix]

    function _GetCommandStatusDetail {
        param(
            [string]$PrefixKey,
            [hashtable]$StateTable
        )

        if (-not $StateTable -or -not $StateTable.ContainsKey('ServerRuntimeState')) { return '' }
        if (-not $StateTable.ServerRuntimeState.ContainsKey($PrefixKey)) { return '' }

        try {
            $entry = $StateTable.ServerRuntimeState[$PrefixKey]
            if ($entry -and $entry.Detail -and "$($entry.Detail)".Trim() -ne '') {
                return "$($entry.Detail)".Trim()
            }
        } catch { }

        return ''
    }

    # ------------------------------------------------------------------
    # Robust command lookup
    # $profile.Commands may be a Hashtable, OrderedDictionary, or (if
    # ConvertTo-Json round-tripped badly) a PSCustomObject.  We try each
    # access method in turn so the command is never missed due to type
    # or case mismatches.
    # ------------------------------------------------------------------
    function _LookupCommand {
        param([object]$CmdsObj, [string]$Name)
        if ($null -eq $CmdsObj) { return $null }

        # 1. Standard dictionary indexer (Hashtable / OrderedDictionary)
        if ($CmdsObj -is [System.Collections.IDictionary]) {
            # Try exact key first
            if ($CmdsObj.Contains($Name)) { return $CmdsObj[$Name] }
            # Case-insensitive scan as fallback (handles OrderedDictionary case issues)
            foreach ($k in $CmdsObj.Keys) {
                if ([string]::Equals($k, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                    return $CmdsObj[$k]
                }
            }
        }

        # 2. PSCustomObject (Commands was not converted by ConvertTo-Hashtable)
        if ($CmdsObj -is [psobject]) {
            foreach ($prop in $CmdsObj.PSObject.Properties) {
                if ([string]::Equals($prop.Name, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                    return $prop.Value
                }
            }
        }

        return $null
    }

    function _ListCommandKeys {
        param([object]$CmdsObj)
        if ($null -eq $CmdsObj) { return @() }
        if ($CmdsObj -is [System.Collections.IDictionary]) { return @($CmdsObj.Keys) }
        if ($CmdsObj -is [psobject]) { return @($CmdsObj.PSObject.Properties.Name) }
        return @()
    }

    if ($null -eq $profile.Commands) {
        if($OperationContext){$OperationContext.TraceDecision('profile-command-missing',1)}
        return @{ Message = "[ERROR] Profile '$prefix' has no Commands section."; Success = $false }
    }

    $cmdDef = _LookupCommand -CmdsObj $profile.Commands -Name $CommandName
    if ($null -eq $cmdDef) {
        if($OperationContext){$OperationContext.TraceDecision('profile-command-missing',1)}
        $available = (_ListCommandKeys -CmdsObj $profile.Commands) -join ', '
        return @{ Message = "[ERROR] Command '$CommandName' not found. Available: $available"; Success = $false }
    }

    if($OperationContext){$OperationContext.TraceDecision('profile-command-found',1)}

    # Extract Type from cmdDef regardless of whether it is a hashtable or PSCustomObject
    $cmdType = $null
    if ($cmdDef -is [System.Collections.IDictionary]) {
        $cmdType = $cmdDef['Type']
        if ($null -eq $cmdType) {
            foreach ($k in $cmdDef.Keys) {
                if ([string]::Equals($k, 'Type', [System.StringComparison]::OrdinalIgnoreCase)) {
                    $cmdType = $cmdDef[$k]; break
                }
            }
        }
    } elseif ($cmdDef -is [psobject]) {
        $tp = $cmdDef.PSObject.Properties['Type']
        if ($tp) { $cmdType = $tp.Value }
    }
    if ($null -eq $cmdType -or "$cmdType".Trim() -eq '') { $cmdType = 'stdin' }

    # Older stock Palworld profiles used an invalid, bodyless REST shutdown.
    # Keep their saved data intact and use ECC's existing safe lifecycle route.
    if($cmdType -eq 'Rest' -and $CommandName -eq 'stop' -and
       (_TestProfileGame -Profile $profile -KnownGame 'Palworld') -and
       $cmdDef.Endpoint -eq '/v1/api/server/shutdown' -and $cmdDef.Method -eq 'POST' -and $null -eq $cmdDef.Body){
        $cmdType='Stop'
    }

    _Log "[$($profile.GameName)] Command debug: name='$CommandName' type='$cmdType'" -Level DEBUG

    $result    = $false
    $resultMsg = ''

    if(Test-EccBackupCommand $CommandName){
        return @{Success=$false; Message='ECC does not request server backups.'}
    }
    $sfProfile=($profile.SaveMethod -eq 'SatisfactoryApi' -or (_TestProfileGame $profile Satisfactory))
    if (($sfProfile -and ($CommandName -eq 'save' -or
        ($cmdType -in 'SendCommand','stdin','Rcon','Telnet' -and (
            (Test-EccSatisfactorySaveCommand $CommandName) -or (Test-EccSatisfactorySaveCommand $cmdDef.Command) -or
            (Test-EccSatisfactorySaveCommand $cmdDef.StdinCommand))))) -or
        ($cmdType -eq 'SatisfactoryApi' -and (Test-EccSatisfactorySaveCommand $cmdDef.Function))) {
        return @{ Success=$false; Message='Satisfactory manages autosaves. To save manually, use SaveGame followed by your chosen save name in the console.' }
    }

    # These two templates define an interactive saveworld independently of
    # lifecycle saves. Keep Discord on its existing approved save policy.
    $manualWorldSave = !$DiscordReply -and $CommandName -eq 'save' -and
        $cmdType -in 'Rcon','Telnet' -and $cmdDef.Command -is [string] -and $cmdDef.Command -eq 'saveworld' -and (
            ($cmdType -eq 'Rcon' -and (_TestProfileGame -Profile $profile -KnownGame Ark)) -or
            ($cmdType -eq 'Telnet' -and (_TestProfileGame -Profile $profile -KnownGame 7DaysToDie)))
    if ($manualWorldSave) {
        if ($OperationContext) { $OperationContext.TraceDecision('profile-command-manual-saveworld',1) }
        $serverAddress = if ($cmdType -eq 'Rcon') { $profile.RconHost } else { $profile.TelnetHost }
        if (($serverAddress -and $serverAddress -notin '127.0.0.1','::1','localhost') -or
            ($script:State.DesktopTrackLaunch -and !(Test-EccDesktopShutdownTarget $prefix $profile $script:State.RunningServers[$prefix]))) {
            return @{Success=$false; Message='Manual save skipped. Verify the local command address and running game in Server Control before retrying.'}
        }
        _Log "[$prefix] Manual save uses the configured $cmdType command. The shutdown save policy is unchanged." -Level DEBUG
    } elseif ($CommandName -eq 'save' -and $cmdType -ne 'Status') {
        if($OperationContext){$OperationContext.TraceDecision('profile-command-save',1)}
        try {
            if (_ShouldSendInGameAnnouncement -Prefix $prefix -Profile $profile -SharedState $state) {
                [void](_SendInGameAnnouncement -Prefix $prefix -Profile $profile -Kind 'save')
            }
        } catch {
            _Log "[$($profile.GameName)] Manual save announcement failed: $($_.Exception.Message)" -Level WARN
        }

        $result = _ExecuteSave -Prefix $prefix -Profile $profile
        $resultMsg = if ($result) {
            New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'save_sent'
        } else {
            New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'command_error' -Values @{
                Command = "'save'"
                Reason  = 'The save command could not be executed for this server.'
            }
        }

        return @{ Message = $resultMsg; Success = $result }
    }

    if($cmdType -in @('Stop','Restart') -and (_TestProfileGame -Profile $profile -KnownGame ProjectZomboid)){
        $request=Start-EccPzLifecycleRequest -SharedState $state -Prefix $prefix -Action $cmdType -Source Discord
        return @{Success=[bool]$request.Accepted;Queued=[bool]$request.Accepted;Message=$request.Reason}
    }
    switch ($cmdType) {
        'Start' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-start-server',1)}
            $reply=@{}
            try { $result=Start-GameServer -Prefix $prefix -CommandReply $reply }
            catch { $_.Exception.Data['EccProfileLifecycleAction']='Start'; throw }
            if ($result -is [string] -and $result -eq 'already_running') {
                return @{Success=$true;AlreadyRunning=$true;Message="[STATUS] $($profile.GameName) already has a running process. This Start launched no new process. Check for [JOINABLE] before connecting.";SendResultMessage=$true}
            }
            if ($result -is [bool] -and $result) {
                if ($reply.LaunchNoticeOutcome -eq 'skipped') {
                    return @{Success=$true;Message="[STATUS] ECC launched the process for $($profile.GameName). Its startup notice was not queued. Wait for [JOINABLE] before connecting.";SendResultMessage=$true}
                }
                if ($reply.LaunchNoticeOutcome -eq 'queued') {
                    return @{Success=$true;Message="[STARTING] ECC launched the process for $($profile.GameName). Wait for [JOINABLE] before connecting.";SendResultMessage=$false}
                }
                # A queue can throw after admission. Never replay a possibly accepted launch notice.
                return @{Success=$true;Message="[STATUS] ECC launched the process for $($profile.GameName). Its startup notice is unconfirmed. Wait for [JOINABLE] before connecting.";SendResultMessage=$false}
            }
            $owners=_GetLifecyclePublishedOwnership $state $prefix -IncludeFailedServerLaunch
            $detail=if ($owners.Retained -gt 0) {'ECC still tracks resources for this profile.'} else {'Check the current process and Program Log before retrying.'}
            return @{Success=$false;Message="[WARNING] Start of $($profile.GameName) did not confirm a new launch. $detail";SendResultMessage=$true}
        }
        'Stop' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-stop-server',1)}
            $reply=@{}
            try { $result=Invoke-SafeShutdown -Prefix $prefix -CommandReply $reply }
            catch { $_.Exception.Data['EccProfileLifecycleAction']='Stop'; throw }
            $owners=_GetLifecyclePublishedOwnership $state $prefix -IncludeFailedServerLaunch
            if ($result -is [bool] -and $result -and $owners.Known -and $owners.Retained -eq 0) {
                $message=switch ($reply.StopPhase) {
                    'already_stopped' { "[STOPPED] $($profile.GameName) was already offline." }
                    'failed_launch_cleanup' { "[STOPPED] ECC finished cleaning up the failed launch for $($profile.GameName)." }
                    default { "[STOPPED] The shutdown routine for $($profile.GameName) completed." }
                }
                if (-not $DiscordReply -and $reply.StopPhase -eq 'stopped') {
                    try { _Webhook $message } catch { Set-EccDiagnosticPublication $state ServerManager Failed }
                }
                return @{Success=$true;Message=$message;SendResultMessage=$true}
            }
            $detail=if ($owners.Retained -gt 0) {'ECC still tracks resources for this profile.'} else {'Check the current process and Program Log before retrying.'}
            return @{Success=$false;Message="[WARNING] Shutdown of $($profile.GameName) is unconfirmed. $detail";SendResultMessage=$true}
        }
        'Restart' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-restart-server',1)}
            $reply=@{CallerPublishes=[bool]$DiscordReply}
            try { $result=Restart-GameServer -Prefix $prefix -CommandReply $reply }
            catch { $_.Exception.Data['EccProfileLifecycleAction']='Restart'; throw }
            if ($result -is [bool] -and $result) {
                if ($reply.LaunchNoticeSkipped) {
                    return @{Success=$true;Message="[STATUS] The restart launch call for $($profile.GameName) returned successfully. Player readiness is unconfirmed. Wait for [JOINABLE] before connecting.";SendResultMessage=$true}
                }
                return @{Success=$true;Message="[STARTING] ECC launched the replacement process for $($profile.GameName). Wait for [JOINABLE] before connecting.";SendResultMessage=$false}
            }
            if ($result -is [string] -and $result -eq 'already_running') {
                return @{Success=$false;AlreadyRunning=$true;Message="[STATUS] ECC found $($profile.GameName) already running. This restart did not launch a replacement. Check for [JOINABLE] before connecting.";SendResultMessage=$true}
            }
            $owners=_GetLifecyclePublishedOwnership $state $prefix -IncludeFailedServerLaunch
            $detail=if ($owners.Retained -gt 0) {'ECC still tracks resources for this profile.'} else {'Check the current process and Program Log before retrying.'}
            return @{Success=$false;Message="[WARNING] The replacement launch for $($profile.GameName) is unconfirmed. $detail";SendResultMessage=$true}
        }
        'Status' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-status',1)}
            $saveMethodLower = ''
            try { $saveMethodLower = "$($profile.SaveMethod)".Trim().ToLowerInvariant() } catch { $saveMethodLower = '' }

            if ($CommandName -eq 'save' -and $saveMethodLower -eq 'none') {
                $result = $true
                $resultMsg = "[SAVE] $($profile.GameName) - no manual save command is available for this server. World saving remains automatic."
            } elseif ($CommandName -eq 'players' -and (_TestProfileGame -Profile $profile -KnownGame 'Valheim')) {
                $result = $true
                $resultMsg = "[PLAYERS] $($profile.GameName) - live player listing is not supported yet for this server."
            } else {
                $status    = Get-ServerStatus -Prefix $prefix
                $result    = $true
                $uptime    = if ($status.Running) { "$([Math]::Round($status.Uptime.TotalMinutes,1)) min" } else { 'N/A' }
                $stateDetail = _GetCommandStatusDetail -PrefixKey $prefix -StateTable $state
                $resultMsg = if($status.RunningKnown -eq $false){
                    '[STATUS] Process discovery is unconfirmed; running/stopped status is unknown. Any existing tracking was retained.'
                } elseif ($status.Running) {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'status_online' -Values @{
                        Pid = $status.Pid
                        Uptime = $uptime
                        StatusDetail = if ([string]::IsNullOrWhiteSpace($stateDetail)) { '' } else { "Status: $stateDetail" }
                    }
                } elseif($status.DiscoveryEvidence.decision -eq 'not_observed'){
                    '[STATUS] No compatible process was observed by the completed lookup; process-tree exit was not independently verified.'
                } else {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'status_offline' -Values @{
                        StatusDetail = if ([string]::IsNullOrWhiteSpace($stateDetail)) { '' } else { "Last state: $stateDetail" }
                    }
                }
            }
        }
        'SendCommand' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-stdin',1)}
            $cmd       = if ($null -ne $cmdDef.Command) { $cmdDef.Command } else { $CommandName }
            if($OperationContext){$OperationContext.TraceDecision('command-attempt-stdin',1)}
            $result    = Send-ServerStdin -Prefix $prefix -Command $cmd
            $parsedPlayers = $null
            if ($result -and (_TestProfileGame -Profile $profile -KnownGame 'Hytale') -and $cmd -eq 'who') {
                Start-Sleep -Milliseconds 900
                $readStatus='read_failed'
                $recentLogText = _ReadRecentProfileLogText -Profile $profile -Prefix $prefix -TailLines 140 -ReadStatus ([ref]$readStatus)
                $parsedPlayers = _ParseHytaleWhoText -Text $recentLogText
                _PlayerPollResult $state $prefix $readStatus hytale_log $null
                $parsedPlayers=$null
            }
            $resultMsg = if ($result) {
                if ((_TestProfileGame -Profile $profile -KnownGame 'Hytale') -and $cmd -eq 'who' -and $parsedPlayers -and $parsedPlayers.Available) {
                    if ([int]$parsedPlayers.Count -le 0) {
                        "[PLAYERS] $($profile.GameName) - no players online."
                    } elseif (@($parsedPlayers.Names).Count -gt 0) {
                        "[PLAYERS] $($profile.GameName) - online: $((@($parsedPlayers.Names)) -join ', ')"
                    } else {
                        "[PLAYERS] $($profile.GameName) - players online: $([int]$parsedPlayers.Count)"
                    }
                } elseif ($CommandName -eq 'save') {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'save_sent'
                } else {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'command_ok' -Values @{ Command = "'$cmd'" }
                }
            } else {
                New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'command_error' -Values @{
                    Command = "'$cmd'"
                    Reason  = 'Check the Program Log if the server ignored the command.'
                }
            }
            if($result){$resultMsg=([string]$resultMsg)+' Input call completed; server acknowledgement unconfirmed.'}
        }
        'stdin' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-stdin',1)}
            $stdinCmd  = if ($null -ne $cmdDef.StdinCommand) { $cmdDef.StdinCommand } else { $CommandName }
            if($OperationContext){$OperationContext.TraceDecision('command-attempt-stdin',1)}
            $result    = Send-ServerStdin -Prefix $prefix -Command $stdinCmd
            $resultMsg = if ($result) {
                if ($CommandName -eq 'save') {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'save_sent'
                } else {
                    New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'command_ok' -Values @{ Command = "'$stdinCmd'" }
                }
            } else {
                New-DiscordGameMessage -Profile $profile -Prefix $prefix -Event 'command_error' -Values @{
                    Command = "'$stdinCmd'"
                    Reason  = 'The command did not make it through the server input path.'
                }
            }
            if($result){$resultMsg=([string]$resultMsg)+' Input call completed; server acknowledgement unconfirmed.'}
        }
        'Rcon' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-rcon',1)}
            $rconHost = if ($null -ne $profile.RconHost)     { $profile.RconHost     } else { '127.0.0.1' }
            $rconPort = if ($null -ne $profile.RconPort)     { [int]$profile.RconPort } else { 25575       }
            $rconPass = if ($null -ne $profile.RconPassword) { $profile.RconPassword } else { ''          }
            $rconCmd  = if ($null -ne $cmdDef.Command)       { $cmdDef.Command       } else { $CommandName }

            if (-not $rconPass) {
                $resultMsg = "[ERROR] RCON password not configured in profile for $($profile.GameName). Add RconPassword to the profile JSON."
            } else {
                _Log "[$($profile.GameName)] RCON -> ${rconHost}:${rconPort} commandCharacters=$($rconCmd.Length); text withheld" -Level DEBUG
                if($OperationContext){$OperationContext.TraceDecision('command-attempt-rcon',1)}
                $playerAttempt=if((_TestProfileGame $profile Minecraft) -and ($CommandName -eq 'players' -or $rconCmd -eq 'list')){_StartPlayerPoll $state $prefix rcon $PlayerRequest}
                $rconResult = Invoke-RconCommand -Host $rconHost -Port $rconPort -Password $rconPass -Command $rconCmd -RequireLogin:($manualWorldSave -or $null -ne $playerAttempt)
                if($playerAttempt -and $rconResult.Success -and (!$rconResult.Evidence.responseFrames -or $rconResult.Evidence.invalidFrames -or $rconResult.Evidence.responseEnd -in 'deadline','read_error')){
                    $rconResult=@{Success=$false;Error='RCON player response unconfirmed.'}
                }
                if($playerAttempt -and !$rconResult.Success){_PlayerPollResult $state $prefix transport_failed rcon $playerAttempt}
                if ($rconResult.Success) {
                    $result    = $true
                    $resp      = $rconResult.Response
                    $parsedPlayers = $null
                    if ((_TestProfileGame -Profile $profile -KnownGame 'Minecraft') -and ($CommandName -eq 'players' -or $rconCmd -eq 'list')) {
                        try {
                            $parsedPlayers = _ParseMinecraftPlayersText -Text $resp
                            if(!$parsedPlayers.Available){_PlayerPollResult $state $prefix parse_failed rcon $playerAttempt}
                            if ($parsedPlayers.Available) {
                                _SetLatestPlayersSnapshot -Prefix $prefix -Names @($parsedPlayers.Names) -Count ([int]$parsedPlayers.Count) -SharedState $state -Source rcon -Attempt $playerAttempt
                                _SyncPlayerActivityFromSnapshot -Prefix $prefix -Profile $profile -SharedState $state -Count ([int]$parsedPlayers.Count)
                                if ($state -and $state.ContainsKey('PlayerQueryState')) {
                                    $state.PlayerQueryState[$prefix] = [ordered]@{
                                        LastAttemptAt = Get-Date
                                        LastSuccessAt = Get-Date
                                        Source        = 'MinecraftRcon'
                                        Note          = $parsedPlayers.Note
                                    }
                                }
                            }
                            Set-JoinableServerRuntimeState -Prefix $prefix -Force -SharedState $state
                        } catch { }
                    }
                    $resultMsg = if ((_TestProfileGame -Profile $profile -KnownGame 'Minecraft') -and ($CommandName -eq 'players' -or $rconCmd -eq 'list') -and $parsedPlayers -and $parsedPlayers.Available) {
                        if ([int]$parsedPlayers.Count -le 0) {
                            "[PLAYERS] $($profile.GameName) - no players online."
                        } elseif (@($parsedPlayers.Names).Count -gt 0) {
                            "[PLAYERS] $($profile.GameName) - online: $((@($parsedPlayers.Names)) -join ', ')"
                        } else {
                            "[PLAYERS] $($profile.GameName) - players online: $([int]$parsedPlayers.Count)"
                        }
                    } elseif ($resp) {
                        "[RCON] $($profile.GameName): $resp"
                    } else {
                        "[RCON] $($profile.GameName): command sent (no response)"
                    }
                    $resultMsg=([string]$resultMsg)+' Response completeness and game acknowledgement unverified.'
                } else {
                    $resultMsg = "[ERROR] RCON failed for $($profile.GameName): $($rconResult.Error)"
                }
            }
        }
        'http' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-http',1)}
            $url = if ($null -ne $cmdDef.Url) { $cmdDef.Url } else { '' }
            if ($url) {
                if($OperationContext){$OperationContext.TraceDecision('command-attempt-http',1)}
                $result    = $null -ne (Invoke-ServerHttp -Prefix $prefix -Url $url)
                $resultMsg = if ($result) { "[OK] HTTP command executed" } else { "[ERROR] HTTP command failed" }
            } else {
                $resultMsg = "[ERROR] No URL configured for HTTP command"
            }
        }
        'Rest' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-rest',1)}
            # Generic REST command (used by Palworld ExtraCommands)
            $Resthost     = if ($null -ne $profile.RestHost)     { $profile.RestHost }     else { '127.0.0.1' }
            $port     = if ($null -ne $profile.RestPort)     { [int]$profile.RestPort } else { 8212        }
            $password = if ($null -ne $profile.RestPassword) { $profile.RestPassword } else { ''           }

            $endpoint = if ($null -ne $cmdDef.Endpoint) { $cmdDef.Endpoint } else { '' }
            $method   = if ($null -ne $cmdDef.Method)   { $cmdDef.Method   } else { 'GET' }
            $body     = if ($null -ne $cmdDef.Body)     { $cmdDef.Body     } else { $null }

            if (-not $endpoint) {
                $resultMsg = "[ERROR] No Endpoint configured for REST command"
            } else {
                _Log "[$($profile.GameName)] REST -> $resthost`:$port $method $endpoint" -Level DEBUG
                if($OperationContext){$OperationContext.TraceDecision('command-attempt-rest',1)}
                $restResult = Invoke-PalworldRestRequest `
                    -RestHost $restHost `
                    -Port $port `
                    -Password $password `
                    -Endpoint $endpoint `
                    -Method $method `
                    -Profile $Profile `
                    -Body $body `
                    -ReturnMeta

                $restMeta=$restResult
                $restResult=if($restMeta.Parsed -ne $null){$restMeta.Parsed}else{$null}
                $acknowledged=$restMeta.Success -eq $true -and [int]$restMeta.Status -ge 200 -and [int]$restMeta.Status -lt 300
                if((_TestProfileGame -Profile $profile -KnownGame 'Palworld')){$acknowledged=$restMeta.Success -eq $true -and [int]$restMeta.Status -eq 200}
                if ($acknowledged) {
                    $result    = $true
                    if ((_TestProfileGame -Profile $profile -KnownGame 'Palworld') -and $CommandName -eq 'save') {
                        $resultMsg = "[SAVE] $($profile.GameName) - world saved successfully."
                    } elseif ((_TestProfileGame -Profile $profile -KnownGame 'Palworld') -and $CommandName -eq 'players') {
                        try{$roster=_GetPalworldRoster $restMeta.Body}catch{$roster=$null}
                        if(!$roster){
                            $result=$false
                            $resultMsg="[ERROR] Incomplete Palworld roster. Refresh the player list."
                        }elseif(!$roster.players.Count){
                            $resultMsg="[PLAYERS] $($profile.GameName) - no players online."
                        }else{
                            $playerNames=@($roster.players|ForEach-Object {$_.name.Trim()})
                            $resultMsg="[PLAYERS] $($profile.GameName) - online: $($playerNames -join ', ')"
                        }
                    } elseif ((_TestProfileGame -Profile $profile -KnownGame 'Palworld') -and ($CommandName -in @('status','info'))) {
                        $playerCount = $null
                        foreach ($candidate in @('players','numPlayers','playerCount','currentPlayers')) {
                            try {
                                if ($restResult -and $restResult.PSObject.Properties[$candidate]) {
                                    $value = $restResult.$candidate
                                    if ($value -is [System.Collections.IEnumerable] -and -not ($value -is [string])) {
                                        $playerCount = @($value).Count
                                    } elseif ($null -ne $value -and "$value" -match '^\d+$') {
                                        $playerCount = [int]$value
                                    }
                                    if ($null -ne $playerCount) { break }
                                }
                            } catch { }
                        }
                        if ($null -ne $playerCount) {
                            $resultMsg = "[STATUS] $($profile.GameName) - players online: $playerCount"
                        } else {
                            $resultMsg = "[STATUS] $($profile.GameName) - REST query completed."
                        }
                    } else {
                        $resultMsg = "[REST] $($profile.GameName): command acknowledged (HTTP $($restMeta.Status))."
                    }
                } else {
                    $status=if($restMeta.Status){[int]$restMeta.Status}else{0}
                    $reason=switch($status){
                        400 {'Request rejected (HTTP 400). Check the endpoint, method and required request body.'}
                        401 {'Authorization refused (HTTP 401). Check the configured REST credentials.'}
                        403 {'Authorization refused (HTTP 403). Check the configured REST permissions.'}
                        404 {'Endpoint not found (HTTP 404). Check the configured API route and server API version.'}
                        0 {'No HTTP response. Check server/API availability and connection settings.'}
                        default {"Request failed (HTTP $status)."}
                    }
                    $resultMsg = "[ERROR] REST command failed for $($profile.GameName). $reason"
                }
            }
        }
        'script' {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-script',1)}
            $scriptPath = if ($null -ne $cmdDef.ScriptPath) { $cmdDef.ScriptPath } else { '' }
            if ($scriptPath) {
                if($OperationContext){$OperationContext.TraceDecision('command-attempt-script',1)}
                $result    = Invoke-CustomScript -Prefix $prefix -ScriptPath $scriptPath
                $resultMsg = if ($result) { "[INFO] Script invocation returned; execution success is not verified" } else { "[ERROR] Script execution failed" }
            } else {
                $resultMsg = "[ERROR] No script path configured"
            }
        }
        'Telnet' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-telnet',1)}
            $telnetHost = if ($null -ne $profile.TelnetHost)     { $profile.TelnetHost }     else { '127.0.0.1' }
            $telnetPort = if ($null -ne $profile.TelnetPort)     { [int]$profile.TelnetPort } else { 8081        }
            $telnetPass = if ($null -ne $profile.TelnetPassword) { $profile.TelnetPassword } else { ''          }
            $telnetCmd  = if ($null -ne $cmdDef.Command)         { $cmdDef.Command         } else { $CommandName }

            if ([string]::IsNullOrWhiteSpace($telnetPass)) {
                $resultMsg = "[ERROR] TelnetPassword not set in profile for $($profile.GameName). Add TelnetPassword to the profile JSON and enable Telnet in serverconfig.xml."
            } else {
                _Log "[$($profile.GameName)] Telnet -> ${telnetHost}:${telnetPort} commandCharacters=$($telnetCmd.Length); text withheld" -Level DEBUG
                if($OperationContext){$OperationContext.TraceDecision('command-attempt-telnet',1)}
                $playerAttempt=if((_TestProfileGame $profile 7DaysToDie) -and $telnetCmd -eq 'listplayers'){_StartPlayerPoll $state $prefix telnet $PlayerRequest}
                $telnetResult = Invoke-TelnetCommand `
                    -Host      $telnetHost `
                    -Port      $telnetPort `
                    -Password  $telnetPass `
                    -Command   $telnetCmd `
                    -RequireLogin:($manualWorldSave -or $null -ne $playerAttempt)

                if($playerAttempt -and !$telnetResult.Success){_PlayerPollResult $state $prefix transport_failed telnet $playerAttempt}
                if ($telnetResult.Success) {
                    $result = $true
                    _Log "[$($profile.GameName)] Telnet response received." -Level DEBUG
                    if ((_TestProfileGame -Profile $profile -KnownGame '7DaysToDie') -and $telnetCmd -eq 'listplayers') {
                        $parsedPlayers = _Parse7DaysToDiePlayersResponse -ResponseText $telnetResult.Response
                        if (-not $parsedPlayers.Available) {
                            Start-Sleep -Milliseconds 700
                            $readStatus='read_failed'
                            $recentLogText = _ReadRecentProfileLogText -Profile $profile -Prefix $prefix -TailLines 200 -ReadStatus ([ref]$readStatus)
                            _PlayerPollResult $state $prefix $readStatus seven_log $playerAttempt
                            $logParsedPlayers = _Parse7DaysToDiePlayersLogText -Text $recentLogText
                            # Tail has no request identity. Leave the direct parse unavailable.
                        }
                        if ($parsedPlayers.Available) {
                            _SetLatestPlayersSnapshot -Prefix $prefix -Names @($parsedPlayers.Names) -Count ([int]$parsedPlayers.Count) -SharedState $state -Source telnet -Attempt $playerAttempt
                            $published=_PlayerEvidenceOwner $state $prefix
                            if($published.Poll.Result -ne 'success' -or $published.Poll.RequestId -ne $playerAttempt.RequestId -or $published.Receipt.RequestId -ne $playerAttempt.RequestId){throw 'Player list is no longer current. Retry the query.'}
                            if ($state -and $state.ContainsKey('PlayerQueryState')) {
                                $state.PlayerQueryState[$prefix] = [ordered]@{
                                    LastAttemptAt = Get-Date
                                    LastSuccessAt = Get-Date
                                    Source        = '7DaysToDieTelnet'
                                    Note          = $parsedPlayers.Note
                                }
                            }
                        }
                    }
                    # Send a clean human-readable message to Discord matching the style of other commands
                    $resultMsg = switch ($telnetCmd) {
                        'saveworld'   { "[INFO] $($profile.GameName) - save command submitted; save completion unverified." }
                        'listplayers' {
                            if (($parsedPlayers) -and $parsedPlayers.Available) {
                                if ([int]$parsedPlayers.Count -le 0) {
                                    "[PLAYERS] $($profile.GameName) - no players online."
                                } elseif (@($parsedPlayers.Names).Count -gt 0) {
                                    "[PLAYERS] $($profile.GameName) - online: $((@($parsedPlayers.Names)) -join ', ')"
                                } else {
                                    "[PLAYERS] $($profile.GameName) - players online: $([int]$parsedPlayers.Count)"
                                }
                            } else {
                                "[OK] $($profile.GameName) - player query completed."
                            }
                        }
                        'version'     { "[OK] $($profile.GameName) - $($telnetResult.Response)"      }
                        default       { "[INFO] $($profile.GameName) - command submitted." }
                    }
                    $resultMsg=([string]$resultMsg)+' Response completeness and game acknowledgement unverified.'
                } else {
                    $resultMsg = "[ERROR] $($profile.GameName) - Telnet command failed. Check the Program Log for details."
                    _Log "[$($profile.GameName)] Telnet error detail: $($telnetResult.Error)" -Level WARN
                }
            }
        }
        'SatisfactoryApi' {
            if($OperationContext){$OperationContext.TraceDecision('command-route-api',1)}
            $sfHost  = if ($null -ne $profile.SatisfactoryApiHost) { $profile.SatisfactoryApiHost } else { '127.0.0.1' }
            $sfPort  = if ($null -ne $profile.SatisfactoryApiPort) { [int]$profile.SatisfactoryApiPort } else { 7777 }
            $sfToken = if ($null -ne $profile.SatisfactoryApiToken) { $profile.SatisfactoryApiToken } else { '' }
            $sfFunc  = if ($null -ne $cmdDef.Function) { $cmdDef.Function } else { '' }

            if (-not $sfFunc) {
                $resultMsg = "[ERROR] No Function specified for SatisfactoryApi command"
            } else {
                _Log "[$($profile.GameName)] SF API -> $sfFunc" -Level DEBUG

                if($OperationContext){$OperationContext.TraceDecision('command-attempt-api',1)}
                $r = Invoke-SatisfactoryApiRequest `
                    -Host     $sfHost `
                    -Port     $sfPort `
                    -Token    $sfToken `
                    -Function $sfFunc

                if ($r.Success) {
                    $result = $true
                    $resultMsg = switch ($sfFunc) {
                        'QueryServerState' {
                            $players = 0
                            $sessionName = 'Unknown'
                            try { $players     = [int]$r.Data.serverGameState.numConnectedPlayers } catch { }
                            try { $sessionName = $r.Data.serverGameState.activeSessionName        } catch { }
                            "[STATUS] $($profile.GameName) - Players: $players   Session: $sessionName"
                        }
                        default {
                            "[OK] $($profile.GameName) - '$sfFunc' completed."
                        }
                    }
                } else {
                    $hint = ''
                    if ([string]::IsNullOrWhiteSpace($sfToken)) {
                        $hint = " No API token set - add it to the SatisfactoryApiToken field in the Profile Editor."
                    }
                    $resultMsg = "[ERROR] $($profile.GameName) - API call '$sfFunc' failed.$hint"
                    _Log "[$($profile.GameName)] SF API error: $($r.Error)" -Level WARN
                }
            }
        }
        default {
            if($OperationContext){$OperationContext.TraceDecision('profile-command-unknown-type',1)}
            $resultMsg = "[ERROR] Unknown command type '$cmdType'. Valid: Start, Stop, Restart, Status, SendCommand, stdin, Rcon, Telnet, Rest, SatisfactoryApi, http, script"
        }
    }

    return @{ Message = $resultMsg; Success = $result }
}

Export-ModuleMember -Function `
    Initialize-ServerManager, Complete-EccServerResources, Sync-RunningServersFromProcesses, Get-ServerStatus, `
    Start-GameServer, Stop-GameServer, Restart-GameServer, Stop-FikaHeadlessManager, `
    Get-ServerRuntimeState, Set-ServerRuntimeState, Clear-ServerRuntimeState, `
    Restore-ServerRuntimeStateFromSharedState, `
    Set-JoinableServerRuntimeState, Set-ObservedPlayersServerRuntimeState, Set-LatestPlayersSnapshot, Get-ProfileHealthSnapshot, ConvertTo-EccProfileHealthView, `
    New-DiscordGameMessage, New-DiscordSystemMessage, Send-DiscordGameEvent, `
    Invoke-SafeShutdown, Invoke-PzExpectedLifecycle, Invoke-ProfileCommand, Invoke-ServerCommandText, `
    Send-ServerStdin, Invoke-ServerHttp, Invoke-CustomScript, `
    Invoke-RconCommand, Invoke-TelnetCommand, Start-ServerMonitor, Add-EccUiGameEvent, `
    Test-TelnetConnection, Test-RconConnection, Test-SatisfactoryApiConnection, Test-StdInConnection, `
    Invoke-HytaleDownloaderCommand, Get-HytaleRequiredFilesStatus, Get-HytaleServerUpdateStatus, `
    Update-HytaleDownloader, Update-HytaleServerFiles

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ServerManager' $script:eccImportClock $false}
