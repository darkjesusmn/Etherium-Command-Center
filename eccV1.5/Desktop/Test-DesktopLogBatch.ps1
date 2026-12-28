$ErrorActionPreference='Stop'
. "$PSScriptRoot/CommandBridge.ps1"
$errors=$null
$ast=[Management.Automation.Language.Parser]::ParseFile("$PSScriptRoot\ServerBridge.ps1",[ref]$null,[ref]$errors)
if($errors){throw $errors[0]}
foreach($fn in $ast.FindAll({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -match 'Desktop(LogBatch|Readers|Logs|Line|HytaleStatus)$'},$true)){
    . ([scriptblock]::Create($fn.Extent.Text))
}
if(!('Ecc.BoundedLogReader' -as [type])){Add-Type -Path "$PSScriptRoot\..\Modules\BoundedLogReader.cs"}
function LocalPath($path){$path}
function Observe-DesktopPlayers($key,$raw){$observed.Add($raw)}
$observed=[Collections.Generic.List[string]]::new()
$state=@{LogQueue=[Collections.Concurrent.ConcurrentQueue[string]]::new();PriorityLaunchJobs=@{'A:Server'=1}}
$reply=@{}
$file=[IO.Path]::GetTempFileName()
$tail=@{Key='A';Runtime=$file;Readers=@{};Profile=@{};Secrets=@{token='fixturesecret'}}
$tails=[Collections.Generic.List[object]]::new()
$tails.Add($tail)
try{
    [IO.File]::WriteAllLines($file,[string[]]@('old1','old2'))
    Update-DesktopReaders $tail -BeforeLaunch
    $rows=@(Read-DesktopLogs)
    [IO.File]::AppendAllLines($file,[string[]]((1..430 | ForEach-Object {"new$_"})+@('fixturesecret','Enter code: avoid')))
    for($i=0;$i -lt 100;$i++){
        Start-Sleep -Milliseconds 20
        $batch=@(Read-DesktopLogs)
        if($batch.Count -gt 200){throw 'overflow'}
        $rows+=$batch
        if($rows.text -contains '[redacted]'){break}
    }
    if(($rows.text -like '[[]History*') -join ',' -ne '[History] old1,[History] old2' -or
       ($rows.text -like 'new*') -join ',' -ne ((1..430 | ForEach-Object {"new$_"}) -join ',') -or
       $observed.Count -ne 432 -or ($rows.text -join '') -match 'avoid|fixturesecret' -or $rows.text -notcontains '[redacted]'){
        throw "Unexpected history or tail $($rows.Count) $($rows.text | Select-Object -First 6)"
    }
    Import-Module "$PSScriptRoot\..\Modules\HytaleDeviceAuth.psm1"
    $commands=[Collections.Generic.List[string]]::new()
    $state.DesktopAuthSend={param($prefix,$command)$commands.Add($command);@{outcome='adapter_returned'}}
    $state.DesktopTrackLaunch=$true
    $tail.Profile.KnownGame='Hytale'
    $tail.Launch=@{Pid=123;StartTime=[datetime]::Now;DesktopReadyReported=$true}
    $state.RunningServers=@{A=$tail.Launch}
    $state.Profiles=@{A=$tail.Profile}
    $state.GameLogSources=@{}
    Initialize-EccHytaleDeviceAuth $state
    $tail.Session=Get-EccHytaleDeviceSession $state A
    $state.HytaleAuthGenerations.A=$tail.Session
    $tail.Rescan=[datetime]::MinValue
    $stamp='[2026/10/17 02:45:47   INFO]    '
    $warning=$stamp+'[HytaleServer] No server tokens configured. Use /auth login to authenticate.'
    $base='https://oauth.accounts.hytale.com/oauth2/device/verify'
    [IO.File]::AppendAllLines($file,[string[]]@(
        "${stamp}[ServerAuthManager] No server tokens configured. Use /auth login to authenticate, or provide tokens via CLI/environment."
        $warning
        "${stamp}[HytaleServer] Hytale Server Booted! [Multiplayer] took 45sec"
    ))
    $null=Read-DesktopLogs
    if($commands.Count -or !$state.HytaleReadiness.A.Booted){throw 'Premature login or missing boot'}
    [IO.File]::AppendAllLines($file,[string[]]@(
        $warning
        $warning
        "${stamp}[AbstractCommand] DEVICE AUTHORIZATION"
        "${stamp}[AbstractCommand] Visit: $base"
        "${stamp}[AbstractCommand] Enter code: TEST-1234"
        "${stamp}[AbstractCommand] Or visit: ${base}?user_code=TEST-1234"
        "${stamp}[AbstractCommand] Waiting for authorization (expires in 599 seconds)..."
    ))
    $authRows=for($i=0;$i -lt 100;$i++){
        Start-Sleep -Milliseconds 20
        Read-DesktopLogs
        if(!$tail.Readers[$file].Work){break}
    }
    $prompt=Get-EccHytaleDevicePrompt $state A
    if(($commands -join ',') -ne '/auth login device' -or !$prompt.ExpiresUtc -or
        $prompt.Url -cne "${base}?user_code=TEST-1234" -or ($authRows.text -join '') -match 'TEST-1234|oauth.accounts' -or
        @($authRows.text -like '*Open Server Login*').Count -ne 1 -or ($authRows.text -join '') -match 'oauth\.accounts\.hytale\.com'){
        throw 'Desktop Hytale command, capture, expiry or redaction failed'
    }
    $script:stopRows=@{}
    $script:launcherChecks=[Collections.Generic.List[object]]::new()
    $now=[datetime]::UtcNow
    foreach($delta in 0,1,4,5,6,10){Invoke-DesktopHytaleStatus A $tail.Launch $prompt ($now.AddSeconds($delta))}
    if(($commands -join ',') -ne '/auth login device,/auth status,/auth status' -or (Test-EccHytaleJoinable $state A)){throw 'Unexpected polling or false login confirmation'}
    $script:stopRows.A=$true
    Invoke-DesktopHytaleStatus A $tail.Launch $prompt ($now.AddSeconds(20))
    if($commands.Count -ne 3){throw 'Polled while stopping'}
    $script:stopRows.Clear()
    $copy=$state.Clone()
    foreach($k in 'HytaleDevicePrompts','HytaleAuthRequests','HytaleReadiness','HytaleDeviceCapture'){
        $copy[$k]=@{A=$state[$k].A.Clone()}
    }
    function Observe-LoginReply($line){
        Update-EccHytaleDeviceAuth $copy @{Prefix='A';Session=$tail.Session;SourceIdentity=$file;AuthGeneration=$tail.Session;AuthLive=$true;Line=$line}
    }
    $check=$stamp+'[CommandManager] Console executed command: auth status'
    foreach($line in @($check,'Token Source: Not authenticated','Session Token: Missing','Identity Token: Missing',
        '<Player> Token Source: OAUTH_DEVICE','Session Token: Present','Identity Token: Present')){Observe-LoginReply $line}
    if(Test-EccHytaleJoinable $copy A){throw 'Negative status accepted'}
    foreach($line in @($check,'Token Source: OAUTH_DEVICE','Session Token: Present','Identity Token: Present')){Observe-LoginReply $line}
    if(!(Test-EccHytaleJoinable $copy A) -or (Get-EccHytaleDevicePrompt $copy A)){throw 'Complete status ignored'}
    [IO.File]::AppendAllLines($file,[string[]]@("${stamp}[ServerAuthManager] Authentication successful! Mode: OAUTH_DEVICE"))
    $null=Read-DesktopLogs
    if(!(Test-EccHytaleJoinable $state A) -or (Get-EccHytaleDevicePrompt $state A)){throw 'Desktop Hytale login did not settle'}
    'PASS Hytale boot, single command, redacted prompt, expiry and authenticated readiness'
    $tail.Session=$null
    [IO.File]::AppendAllLines($file,[string[]](1..200 | ForEach-Object {"stale$_"}))
    $null=Read-DesktopLogs
    $tail.Launch.DesktopRoster=@{Count=0;source=$tail.Readers[$file]}
    $script:desktopRosters.A=@{source=$tail.Readers[$file]}
    [IO.File]::WriteAllLines($file,[string[]]@('rotated'))
    Start-Sleep -Milliseconds 100
    $after=@(Read-DesktopLogs)
    Start-Sleep -Milliseconds 100
    $after+=@(Read-DesktopLogs)
    if(($after.text -like 'stale*') -or $after.text -notcontains 'rotated'){throw 'rotation'}
    if($tail.Launch.DesktopRoster -or !$script:desktopRosters.A.invalid){throw 'rotation retained stale player evidence'}
    [IO.File]::Delete($file)
    $missing=@(Read-DesktopLogs)
    if($missing.logEvent -notcontains 'missing'){throw 'missing source'}
    [IO.File]::WriteAllLines($file,[string[]]@('resumed'))
    $resumed=@(Read-DesktopLogs)
    if($resumed.logEvent -notcontains 'resumed'){throw 'resume'}
    $source=$tail.Readers[$file]
    Stop-DesktopLogBatch $source
    $source.History=@{Path=$file;End=1}
    $null=Read-DesktopLogs
    $tail.Closed=$true
    $cancelled=@(Read-DesktopLogs)
    if($source.Work -or $source.History -or !($cancelled.text -like '*cancelled*')){throw 'cancel'}
    "PASS $($rows.Count) history, concurrent live rows, redaction, full queue rotation, missing, resume, cancel"
}finally{
    foreach($source in $tail.Readers.Values){Stop-DesktopLogBatch $source}
    if($script:logPool){$script:logPool.Dispose()}
    [IO.File]::Delete($file)
}
