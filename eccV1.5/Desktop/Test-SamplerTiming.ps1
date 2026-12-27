# Run in fresh Windows PowerShell. Empty roots keep the real MTA worker idle.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\PerformanceBridge.ps1"
$modules=Join-Path (Split-Path $PSScriptRoot) Modules
$script:eccWork=@{}
Start-DesktopPerformance $modules
try{
    $mail=$script:treeFeed.Mail
    $wait=[Diagnostics.Stopwatch]::StartNew()
    while(!$mail.Result -and !$mail.Error -and !$script:treeFeed.Job.IsCompleted -and $wait.Elapsed.TotalSeconds -lt 20){Start-Sleep -Milliseconds 50}
    if(!$mail.Result -or $mail.DiskError -or $mail.TimingFailed){throw "Worker startup failed $($mail.Error) $($mail.DiskError) $($mail.TimingFailed)"}
    $reading=[Ecc.MetricReading]::new('cpu.percent',1,'Valid',1)
    $sample=[Ecc.PerformanceSample]::new([datetime]::UtcNow,1,'fixture',@($reading))
    if(!$sample.Find('cpu.percent')){throw 'History lookup failed'}
    $graph=[Ecc.PerformanceGraph]::new('fixture','cpu.percent','CPU','%',1,100,$false)
    try{$graph.RefreshHistory([Ecc.PerformanceHistory]::new(),2)}finally{$graph.Dispose()}
    $owner=[Ecc.DiskTraceSession]::new()
    $owner.Dispose()
    if($owner.State -ne 'Stopped'){throw 'Owner must be stopped'}
    try{[void]$owner.TryStart();throw 'Stopped owner started'}catch [InvalidOperationException]{}
    $sink=[Ecc.DiskTraceCorrelation]::new()
    $profiles=[Ecc.DiskProfileOwnership[]]@()
    $batch=$null
    if(!$sink.TryTakeDeliveredBatchThrough(20,$profiles,[ref]$batch)){throw 'No fixture batch'}
    $ledger=[Ecc.RollingProfileDiskAccounting]::new($profiles,10)
    if(!$ledger.Evaluate($batch,20,$profiles).IntervalConsumed){throw 'Ledger refused'}
    $result=$null
    if([Ecc.ContinuousProfileDiskCapture]::new($owner,$sink,$profiles,10).TryComplete($profiles,[ref]$result)){throw 'Unexpected delivery'}
    if([Ecc.ProfileDiskCapture]::new($owner,$sink,$profiles,10).Complete($profiles).Certified){throw 'Unexpected certification'}
    if(![Ecc.WindowsDiskProcessProbe]::new().Read($PID).Valid){throw 'Current process identity unavailable'}
    try{[void][Ecc.DiskTraceDecoder]::Decode($null);throw 'Null record accepted'}catch [ArgumentNullException]{}
    Update-DesktopPerformance @{} @()
    $failed='DiskTraceSession','ProfileDiskCapture','DiskTraceDecoder'
    foreach($label in 'Import.PerformanceHistory','Import.DiskTraceSession','Sampler.PerformanceHistory','Sampler.PerformanceGraph','Sampler.DiskTraceSession','Sampler.DiskTraceCorrelation','Sampler.RollingProfileDiskAccounting','Sampler.ContinuousProfileDiskCapture','Sampler.ProfileDiskCapture','Sampler.DiskProcessIdentity','Sampler.DiskTraceDecoder'){
        $stat=$script:eccWork[$label]
        if($stat.calls -ne 1 -or $stat.ms -lt 0 -or $stat.errors -ne [int]($label.Substring(8) -in $failed)){throw "Invalid span $label $($stat|ConvertTo-Json -Compress)"}
    }
    $script:eccWork | ConvertTo-Json -Compress
    $script:eccWork.Clear()
    Update-DesktopPerformance @{} @()
    if($script:eccWork.Count){throw 'Sampler replayed prior totals'}
    try{[void][Ecc.DiskTraceDecoder]::Decode($null);throw 'Null record accepted'}catch [ArgumentNullException]{}
    Update-DesktopPerformance @{} @()
    $rejected=$script:eccWork['Sampler.DiskTraceDecoder']
    if($rejected.calls -ne 1 -or $rejected.errors -ne 1 -or $rejected.ms -ne 0){throw 'Untimed rejection lost'}
}finally{Stop-DesktopPerformance}
