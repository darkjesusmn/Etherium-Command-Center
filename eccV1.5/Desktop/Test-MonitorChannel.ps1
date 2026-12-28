# Run in Windows PowerShell. Does not request UAC, start ETW or install drivers.
[CmdletBinding()]
param([ValidateRange(14,180)][int]$ConsentSeconds=14)
$ErrorActionPreference='Stop'
$timer=[Diagnostics.Stopwatch]::StartNew()
. "$PSScriptRoot\PerformanceBridge.ps1"
$modules=Join-Path (Split-Path $PSScriptRoot) Modules
$channel=New-EccMonitorChannel -PendingConsent
$saved=$env:ECC_METRICS_KEY
try{
    Write-Verbose '[DEBUG] Checking the private mapping, reader and delayed monitor handshake.'
    $acl=$channel.Map.GetAccessControl().GetAccessRules($true,$true,[Security.Principal.SecurityIdentifier])
    if($acl.Count -ne 1 -or $acl[0].IdentityReference -ne [Security.Principal.WindowsIdentity]::GetCurrent().User){throw 'Unexpected access list'}
    $view=Open-EccMonitorView $channel.Key
    $wire='MCSV:123:639025671100000000:RunningServers;SPT:456:639025671100000001:FikaHeadlessManagers'
    if((ConvertTo-EccMonitorRoots (ConvertFrom-EccMonitorRoots $wire)) -cne $wire){throw 'Identity serialization'}
    foreach($invalid in 'MCSV:0:1:RunningServers','bad:2147483648:3:RunningServers','test:1:2:Arbitrary','..\test:1:2:RunningServers',($wire+';garbage')){
        if((ConvertFrom-EccMonitorRoots $invalid).Count){throw 'Invalid profile identity accepted'}
    }
    Write-EccMetricBlock $view 32768 8192 '{"Temperature":48,"Status":"Ready"}'
    if((Read-EccMonitorCpu $channel.Key).Temperature -ne 48){throw 'Temperature missing'}
    $view.Write(32768,[datetime]::UtcNow.AddSeconds(-20).Ticks)
    if(Read-EccMonitorCpu $channel.Key){throw 'Stale temperature'}
    $view.Write(32768,[datetime]::UtcNow.Ticks)
    $view.Write(32776,[int]2147483647)
    if(Read-EccMonitorCpu $channel.Key){throw 'Bad size'}
    $env:ECC_METRICS_KEY=$channel.Key
    Start-DesktopPerformance $modules
    $mail=$script:treeFeed.Mail
    $mail.Roots=ConvertFrom-EccMonitorRoots $wire
    # Hold the real MTA reader past its normal packet deadline. No GUI or
    # elevated process is needed to simulate a user deciding at the UAC prompt.
    Write-Verbose "[CONTEXT] Simulating a $ConsentSeconds second approval delay before publishing disk data."
    Start-Sleep -Seconds $ConsentSeconds
    if($mail.Fallback -or $mail.TimingFailed){throw 'Disk reader abandoned pending consent'}
    $view.Write(20,[int]0)
    $packet=@{signature=$wire;serial=1;rows=@{MCSV=@{read=123;write=8}};elapsed=2;failed=$false}
    Write-EccMetricBlock $view 65536 409600 (ConvertTo-Json -InputObject $packet -Depth 4 -Compress)
    for($i=0;$i -lt 40 -and !$mail.Result;$i++){Start-Sleep -Milliseconds 100}
    if($mail.Result.Rows.MCSV.read -ne 123 -or (Read-EccMetricBlock $view 64 16384 5) -cne $wire){throw 'MTA result mismatch'}
    Stop-DesktopPerformance
    # A cancelled launch must also work for a reader that connects after
    # dismissal. It must return without consuming a packet or starting ETW.
    $cancelled=New-EccMonitorChannel -PendingConsent
    $probe=@{Key=$cancelled.Key;Stop=[Threading.ManualResetEvent]::new($false);Roots=@{}}
    try{
        [void]$probe.Stop.Set()
        Invoke-EccMonitorClient $probe
        [void]$probe.Stop.Reset()
        $cancelled.View.Write(4,[int]1)
        $cancelled.View.Write(20,[int]0)
        Invoke-EccMonitorClient $probe
        if($probe.Result -or $cancelled.View.ReadInt64(64)){throw 'A cancelled monitor accepted work'}
    }finally{
        $probe.Stop.Dispose()
        Stop-EccMonitor $cancelled
    }
    Import-Module "$modules\HardwareMetrics.psm1" -DisableNameChecking
    $sensor=[pscustomobject]@{Name='System';SensorType='Temperature';Value=43;ValuesTimeWindow=[timespan]::FromHours(24)}
    $chip=[pscustomobject]@{HardwareType='SuperIO';Sensors=@($sensor)}
    Add-Member -InputObject $chip -MemberType ScriptMethod -Name Update -Value {}
    $board=@{Hardware=@(@{HardwareType='Motherboard';SubHardware=@($chip)})}
    if(& (Get-Module HardwareMetrics) {Get-EccCpuSocketTemperature $board}){throw 'Non-CPU sensor selected'}
    $sensor.Name='CPU Socket'
    if((& (Get-Module HardwareMetrics) {Get-EccCpuSocketTemperature $board}) -ne 43){throw 'Socket not selected'}
    if($sensor.ValuesTimeWindow -ne [timespan]::Zero){throw 'Unexpected duplicate sensor history'}
    # Exercise the real control loop in a normal child token with empty roots.
    # Substitute only the role check and the actual physical CPU probe.
    Write-EccMetricBlock $view 64 16384 ''
    $view.Write(65536,0L)
    $job=Start-Job -ArgumentList $PSScriptRoot,$channel.Key,$PID -ScriptBlock {
        param($folder,$key,$owner)
        $ErrorActionPreference='Stop'
        . "$folder\PerformanceBridge.ps1"
        function Test-EccMonitorAdmin {return $true}
        function Import-Module($Name,[switch]$DisableNameChecking,[switch]$PassThru){
            New-Module -ScriptBlock {
                function Get-EccNativeCpuTemperature {@{Temperature=49;Status='Ready'}}
                function Complete-EccHardwareSensors {}
            }
        }
        $PID
        Invoke-EccHardwareMonitor $key $owner
    }
    try{
        for($i=0;$i -lt 100 -and !$job.HasMoreData;$i++){Start-Sleep -Milliseconds 50}
        for($i=0;$i -lt 100 -and !$job.ChildJobs[0].Output.Count;$i++){Start-Sleep -Milliseconds 50}
        $view.Write(16,[int]$job.ChildJobs[0].Output[0])
        for($i=0;$i -lt 100 -and !$view.ReadInt64(65536) -and $job.State -eq 'Running';$i++){Start-Sleep -Milliseconds 100}
        $view.Write(4,[int]1)
        if(!(Wait-Job $job -Timeout 10)){throw 'Helper failed to stop'}
        $null=Receive-Job $job
        if(!$view.ReadInt64(24) -or !$view.ReadInt64(65536) -or (Read-EccMonitorCpu $channel.Key).Temperature -ne 49){throw 'Monitor loop failed'}
    }finally{Remove-Job $job -Force}
    function Start-Process {throw 'Simulated UAC denial'}
    try{Start-EccMonitor;throw 'Unexpected monitor launch'}catch{if($_.Exception.Message -ne 'Simulated UAC denial'){throw}}
    'PASS private channel, identity filtering, stale/malformed frames, MTA disk sample after delayed consent, cancellation and late reader, socket sensor selection, helper loop/exit, simulated consent denial'
}catch{
    Write-Verbose "[ERROR] Monitor fixture failed at line $($_.InvocationInfo.ScriptLineNumber). Check channel access, packet freshness and consent handling."
    throw
}finally{
    Write-Verbose "[PERF] Monitor fixture elapsed $($timer.ElapsedMilliseconds) ms."
    Stop-DesktopPerformance
    $env:ECC_METRICS_KEY=$saved
    if($view){$view.Dispose()}
    Stop-EccMonitor $channel
}
