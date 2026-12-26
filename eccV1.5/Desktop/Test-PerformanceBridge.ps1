# Disposable numeric fixtures only. Never start ETW, a server or the installer.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\PerformanceBridge.ps1"
$modules=Join-Path (Split-Path $PSScriptRoot) Modules
Import-Module (Join-Path $modules ProfilePerformance.psm1) -DisableNameChecking
$collector=New-EccProfileCollectorState
$collector.LogicalProcessors=2
$start=[datetime]::UtcNow
$ticks=$start.Ticks-($start.Ticks%10L)
$roots=@{test=@([pscustomobject]@{Pid=10;StartedUtc=$ticks;Kind='RunningServers'})}
$observed=@(
    [pscustomobject]@{Pid=10;ParentPid=0;StartedUtc=$ticks;CpuSeconds=0;WorkingSetBytes=1GB}
    [pscustomobject]@{Pid=11;ParentPid=10;StartedUtc=$ticks+10;CpuSeconds=0;WorkingSetBytes=2GB}
)
$first=ConvertTo-EccProfilePerformanceSamples $collector $roots $observed 1
if($first.test.Find('cpu.percent').Quality -ne 'Baseline'){throw 'CPU baseline'}
$observed[1].CpuSeconds=1
$second=ConvertTo-EccProfilePerformanceSamples $collector $roots $observed 2
if($second.test.Find('cpu.percent').Value -ne 50 -or $second.test.Find('ram.working_set.bytes').Value -ne 3GB){throw 'Descendant totals'}
if($null -ne $second.test.Find('disk.read.bytes_per_second').Value){throw 'Unavailable disk'}
$roots.other=$roots.test
$both=ConvertTo-EccProfilePerformanceSamples $collector $roots $observed 3
if($both.test.Find('cpu.percent').Quality -ne 'Ambiguous'){throw 'Overlap'}
$roots.Remove('other')
$treeFeed=@{Mail=@{Result=@{Roots=$roots;Rows=@{test=@{time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds();cpu=50;ram=3;read=0}}}}}
$state=@{RunningServers=@{test=@{Pid=10;Process=@{StartTime=$start}}}}
$row=@{online=$true;prefix='test'}
Update-DesktopPerformance $state @($row)
if($row.cpu -ne 50 -or $row.tree.read -ne 0 -or $null -ne $row.tree.write){throw 'Tree projection'}
$state.RunningServers.test.Process.StartTime=$start.AddSeconds(1)
$row=@{online=$true;prefix='test'}
Update-DesktopPerformance $state @($row)
if($row.tree){throw 'Reused PID'}
$state.RunningServers.test.Process.StartTime=$start
$treeFeed.Mail.Result.Rows.test.time-=6000
Update-DesktopPerformance $state @($row)
if($row.tree){throw 'Stale tree'}
$treeFeed=$null
try{
    Start-DesktopPerformance $modules
    $watch=[Diagnostics.Stopwatch]::StartNew()
    while(!$treeFeed.Mail.Result -and !$treeFeed.Mail.Error -and $watch.Elapsed.TotalSeconds -lt 12){Start-Sleep -Milliseconds 100}
    if(!$treeFeed.Mail.Result -or $treeFeed.Mail.DiskError){throw "Idle worker unavailable $($treeFeed.Mail.Error) $($treeFeed.Mail.DiskError)"}
}finally{Stop-DesktopPerformance}
'PASS descendant CPU and RAM, overlap, disk gaps and zero, PID reuse, staleness, idle worker release'
