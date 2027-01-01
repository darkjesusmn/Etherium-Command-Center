param([string]$MonitorKey,[int]$MonitorOwner)

# Do not pass the private channel name to launched games or their scripts.
if([IO.Path]::GetFileName($MyInvocation.ScriptName) -eq 'ServerBridge.ps1'){
    $script:eccTreeSession=$env:ECC_METRICS_KEY
    $env:ECC_METRICS_KEY=$null
}

# One random, logon-session-local mapping per launch. Same user only, no
# files, commands, paths or object deserialization from the lower token.
function Test-EccMonitorAdmin {
    $id=[Security.Principal.WindowsIdentity]::GetCurrent()
    try{return [Security.Principal.WindowsPrincipal]::new($id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)}
    finally{$id.Dispose()}
}
function New-EccMonitorChannel([switch]$PendingConsent) {
    $key=[guid]::NewGuid().ToString('N')
    $acl=[IO.MemoryMappedFiles.MemoryMappedFileSecurity]::new()
    $acl.SetAccessRuleProtection($true,$false)
    $id=[Security.Principal.WindowsIdentity]::GetCurrent()
    try{$acl.AddAccessRule([Security.AccessControl.AccessRule[IO.MemoryMappedFiles.MemoryMappedFileRights]]::new($id.User,'FullControl','Allow'))}
    finally{$id.Dispose()}
    $map=[IO.MemoryMappedFiles.MemoryMappedFile]::CreateNew("Local\EccMetrics-$key",512KB,'ReadWrite','None',$acl,'None')
    try{
        $view=$map.CreateViewAccessor()
        $view.Write(0,[int]$PID)
        $view.Write(8,[Diagnostics.Process]::GetCurrentProcess().StartTime.ToUniversalTime().Ticks)
        # Only the update launcher shares a channel before Windows consent.
        if($PendingConsent){$view.Write(20,[int]1)}
        return @{Map=$map;View=$view;Key=$key}
    }catch{if($view){$view.Dispose()};$map.Dispose();throw}
}
function Open-EccMonitorView([string]$key){
    if($key -cnotmatch '\A[a-f0-9]{32}\z'){throw 'Invalid monitoring session.'}
    $map=[IO.MemoryMappedFiles.MemoryMappedFile]::OpenExisting("Local\EccMetrics-$key")
    try{return $map.CreateViewAccessor()}finally{$map.Dispose()}
}
function Start-EccMonitor {
    $channel=New-EccMonitorChannel
    try{
        Start-EccMonitorProcess $channel
        return $channel
    }catch{Stop-EccMonitor $channel;throw}
}
function Start-EccMonitorProcess($channel){
    $system=[Environment]::SystemDirectory
    $argsLine='-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + $PSScriptRoot + '\PerformanceBridge.ps1" -MonitorKey '+$channel.Key+' -MonitorOwner '+$PID
    $helper=Start-Process -FilePath "$system\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList $argsLine -Verb RunAs -WindowStyle Hidden -WorkingDirectory $system -PassThru -ErrorAction Stop
    try{
        $channel.View.Write(16,[int]$helper.Id)
        $channel.View.Write(20,[int]0)
    }finally{$helper.Dispose()}
}
function Stop-EccMonitor($channel){
    try{$channel.View.Write(4,[int]1)}
    finally{$channel.View.Dispose();$channel.Map.Dispose()}
}

# Single writer per slot. A zero timestamp marks an incomplete publication.
function Write-EccMetricBlock($view,[long]$offset,[int]$limit,[string]$text){
    $bytes=[Text.Encoding]::UTF8.GetBytes($text)
    if($bytes.Length -gt $limit){throw 'Monitor payload too large.'}
    $view.Write($offset,0L)
    [Threading.Thread]::MemoryBarrier()
    $view.Write($offset+8,[int]$bytes.Length)
    if($bytes.Length){$view.WriteArray($offset+12,$bytes,0,$bytes.Length)}
    [Threading.Thread]::MemoryBarrier()
    $view.Write($offset,[datetime]::UtcNow.Ticks)
}
function Read-EccMetricBlock($view,[long]$offset,[int]$limit,[int]$seconds,[ref]$ageMs){
    $stamp=$view.ReadInt64($offset)
    $age=[datetime]::UtcNow.Ticks-$stamp
    if($age -lt 0 -or $age -gt $seconds*10000000L){return}
    [Threading.Thread]::MemoryBarrier()
    $size=$view.ReadInt32($offset+8)
    if($size -lt 0 -or $size -gt $limit){return}
    $bytes=[byte[]]::new($size)
    if($size){[void]$view.ReadArray($offset+12,$bytes,0,$size)}
    [Threading.Thread]::MemoryBarrier()
    if($view.ReadInt64($offset) -eq $stamp){
        if($ageMs){$ageMs.Value=[long][math]::Ceiling($age/10000.0)}
        return [Text.Encoding]::UTF8.GetString($bytes)
    }
}
function ConvertTo-EccMonitorRoots($roots){
    $records=foreach($name in ($roots.Keys|Sort-Object)){
        foreach($entry in $roots[$name]){
            '{0}:{1}:{2}:{3}' -f $name,$entry.Pid,$entry.StartedUtc,$entry.Kind
        }
    }
    return $records -join ';'
}
function ConvertFrom-EccMonitorRoots([string]$wire){
    $roots=@{}
    if(!$wire){return $roots}
    $records=$wire.Split(';')
    if($records.Length -gt 128){return @{}}
    foreach($record in $records){
        if($record -cnotmatch '\A([A-Za-z0-9_-]{1,32}):([1-9][0-9]{0,9}):([1-9][0-9]{0,17}):(RunningServers|FikaHeadlessManagers)\z'){return @{}}
        $name=$Matches[1]
        if(!$roots.ContainsKey($name)){$roots[$name]=@()}
        if([long]$Matches[2] -gt [int]::MaxValue -or $roots[$name].Count -ge 2){return @{}}
        $roots[$name]+=[pscustomobject]@{Pid=[int]$Matches[2];StartedUtc=[long]$Matches[3];Kind=$Matches[4]}
        if($roots.psbase.Count -gt 64){return @{}}
    }
    return $roots
}
function Read-EccMonitorCpu($key,[ref]$readState){
    # A missing publication permits local fallback. A corrupt one needs a
    # separate diagnosis even if the local provider supplies a temperature.
    if($readState){$readState.Value='unavailable'}
    try{
        $access=Open-EccMonitorView $key
        try{
            $ageMs=$null
            $raw=Read-EccMetricBlock $access 32768 8192 16 ([ref]$ageMs)
            if($raw){
                if($readState){$readState.Value='invalid'}
                $reading=ConvertFrom-Json -InputObject $raw -ErrorAction Stop
                if($reading -isnot [pscustomobject] -or $reading.Status -isnot [string] -or
                    $reading.Status -cnotin 'Ready','NeedsDriver','Unavailable','CpuNotDetected','FxSensorUnavailable','CleanupPending'){return $null}
                $value=$reading.Temperature
                if($reading.Status -ceq 'Ready'){
                    if(($value -isnot [double] -and $value -isnot [decimal] -and $value -isnot [int] -and $value -isnot [long]) -or
                        !($value -gt 0 -and $value -lt 150)){return $null}
                }elseif($null -ne $value){return $null}
                Add-Member -InputObject $reading NoteProperty MonitorAgeMs $ageMs -Force
                if($readState){$readState.Value='read'}
                return $reading
            }
        }finally{$access.Dispose()}
    }catch{return $null}
}
function Invoke-EccMonitorClient($mail){
    $elapsed=[Diagnostics.Stopwatch]::StartNew()
    $outcome='MonitorUnavailable'
    $access=$null
    try{
        $access=Open-EccMonitorView $mail.Key
        # The first packet deadline measures the helper, not time spent at
        # the Windows prompt. Only the background disk reader waits here.
        if($access.ReadInt32(20)){
            $outcome='MonitorOwnerLost'
            $launcher=[Diagnostics.Process]::GetProcessById($access.ReadInt32(0))
            try{
                if($launcher.StartTime.ToUniversalTime().Ticks -ne $access.ReadInt64(8)){$outcome='MonitorIdentity';return}
                while($access.ReadInt32(20)){
                    if($access.ReadInt32(4) -or $mail.Stop.WaitOne(250)){$outcome='MonitorStopped';return}
                    if($launcher.HasExited){return}
                }
            }finally{$launcher.Dispose()}
        }
        if($access.ReadInt32(4) -or $mail.Stop.WaitOne(0)){$outcome='MonitorStopped';return}
        $outcome='MonitorUnavailable'
        $last=[Diagnostics.Stopwatch]::StartNew()
        do{
            $roots=$mail.Roots
            $wire=ConvertTo-EccMonitorRoots $roots
            Write-EccMetricBlock $access 64 16384 $wire
            $raw=Read-EccMetricBlock $access 65536 409600 5
            if($raw){
                $packet=ConvertFrom-Json -InputObject $raw
                if($packet.signature -ceq $wire -and $packet.serial -ne $serial){
                    $serial=$packet.serial
                    $last.Restart()
                    $rows=@{}
                    foreach($p in $packet.rows.PSObject.Properties){$rows[$p.Name]=$p.Value}
                    $mail.Result=@{Rows=$rows;Roots=$roots;elapsed=$packet.elapsed;failed=$packet.failed}
                    if($packet.work){$mail.Work=$packet.work}
                }
            }
            if($access.ReadInt32(4)){$outcome='MonitorStopped';return}
            if($last.ElapsedMilliseconds -gt 12000){$outcome='MonitorTimeout';return}
        }until($mail.Stop.WaitOne(500))
        $outcome='MonitorStopped'
    }finally{
        if($access){$access.Dispose()}
        # Publish exactly one terminal observation. Never forward the private
        # channel key, process identity or an exception from the worker.
        $mail.Handoff=@{Name=$outcome;Span=@{calls=1;errors=[int]($outcome -ne 'MonitorStopped');ms=$elapsed.Elapsed.TotalMilliseconds}}
    }
}

# The command runspace publishes immutable identity snapshots. Only the MTA
# sampler owns baselines, trace resources and probe handles.
$script:treeFeed=$null
function Start-DesktopPerformance($moduleDir){
    $key=if($script:eccTreeSession){$script:eccTreeSession}else{$env:ECC_METRICS_KEY}
    $mail=[hashtable]::Synchronized(@{Key=$key;Roots=@{};Stop=[Threading.ManualResetEvent]::new($false)})
    $worker=[PowerShell]::Create()
    $runspace=[RunspaceFactory]::CreateRunspace()
    $runspace.ApartmentState='MTA'
    $runspace.ThreadOptions='ReuseThread'
    $runspace.Open()
    $worker.Runspace=$runspace
    $sampleLoop={
        param($modules,$mail)
        $ErrorActionPreference='Stop'
        $WarningPreference='SilentlyContinue'
        if($mail.Key){
            try{
                . (Join-Path (Split-Path $modules) 'Desktop\PerformanceBridge.ps1')
                Invoke-EccMonitorClient $mail
            }catch{if(!$mail.Handoff){$mail.TimingFailed=$true}}
            if($mail.Stop.WaitOne(0)){return}
            $mail.Fallback='Privileged monitor unavailable. Using local counters. '
        }
        # The MTA worker and ETW reader must never execute a command-runspace
        # scriptblock. Aggregate fixed labels in memory and drain on the caller.
        try{
            if(!('Ecc.SamplerTotals' -as [type])){
                Add-Type -TypeDefinition @"
using System;
using System.Collections;
using System.Diagnostics;
namespace Ecc {
    public static class SamplerTotals {
        static readonly object gate = new object();
        static Hashtable totals = new Hashtable();
        public static void Install() {
            AppDomain.CurrentDomain.SetData("Ecc.SamplerReport", new Action<string,long,bool>(Record));
        }
        static void Record(string key, long started, bool failed) {
            try {
                double ms = started == 0 ? 0 : (Stopwatch.GetTimestamp()-started)*1000.0/Stopwatch.Frequency;
                lock(gate) {
                    var row = totals[key] as Hashtable;
                    if (row == null) totals[key] = row = new Hashtable {{"calls",0},{"errors",0},{"ms",0.0}};
                    row["calls"] = (int)row["calls"]+1;
                    row["ms"] = (double)row["ms"]+ms;
                    if (failed) row["errors"] = (int)row["errors"]+1;
                }
            } catch { }
        }
        public static Hashtable Drain() {
            lock(gate) {
                var previous = totals;
                if (previous.Count != 0) totals = new Hashtable();
                return previous.Count == 0 ? null : previous;
            }
        }
    }
}
"@
            }
            [Ecc.SamplerTotals]::Install()
        }catch{$mail.TimingFailed=$true}
        $shared=[hashtable]::Synchronized(@{})
        try{
            $identity=[Security.Principal.WindowsIdentity]::GetCurrent()
            try{$elevated=[Security.Principal.WindowsPrincipal]::new($identity).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)}
            finally{$identity.Dispose()}
            $provider=Import-Module (Join-Path $modules ProfilePerformance.psm1) -PassThru -DisableNameChecking
            $collector=New-EccProfileCollectorState
            try{
                Import-Module (Join-Path $modules ProfileDiskWorker.psm1) -DisableNameChecking
                $shared.ProfileDiskWorker=New-EccProfileDiskWorker
                # A desktop worker's security token cannot gain elevation by retrying.
                # Always try once, since delegated trace rights need not imply admin.
                $shared.ProfileDiskWorker.SuspendOnAccessDenied=$true
            }catch{$mail.DiskError='Disk capture module unavailable'}
            do{
                $clock=[Diagnostics.Stopwatch]::StartNew()
                $roots=$mail.Roots
                $failed=$roots.Count -gt 64
                $processes=@()
                if($roots.Count -and !$failed){
                    try{$processes=@(& $provider {_ReadEccProfileTopology})}catch{$failed=$true}
                }
                $samples=ConvertTo-EccProfilePerformanceSamples $collector $roots $processes ([Ecc.PerformanceHistory]::NowSeconds) -TopologyUnavailable:$failed
                if($shared.ProfileDiskWorker){
                    $samples=Invoke-EccProfileDiskCollection $shared $collector $samples
                }
                $status=$shared._MetricProfileDiskStatus
                $health=if($mail.DiskError){$mail.DiskError}else{
                    $parts=if($status.AccessDenied -and $status.Phase -eq 'Unavailable'){
                        if($elevated){@('Disk capture Unavailable: Windows denied disk trace access (5). Check trace permissions on this host and restart ECC.')}
                        else{@('Disk capture Unavailable: Windows denied disk trace access (5). Restart ECC as administrator to enable per-server disk readings.')}
                    }else{@("Disk capture $($status.Phase)",$status.Detail)}
                    $parts=@($parts)
                    if($status.Verification){$parts+="Verification $($status.Verification.Outcome)"}
                    if($status.RetrySeconds){$parts+="Retry in $($status.RetrySeconds)s"}
                    if($status.FailureContext){
                        $parts+="Trace failures $($shared.ProfileDiskWorker.FailureSequence)"
                        foreach($source in $status.FailureContext.LossSources){
                            if($source.firstReportedLoss){$parts+="$($source.source) reported trace loss"}
                        }
                        foreach($source in $status.FailureContext.CapacitySources){
                            if($source.status -eq 'observed'){$parts+="$($source.source) capacity $($source.snapshot.occupancy)/$($source.snapshot.capacity)"}
                        }
                    }
                    $parts -join ' / '
                }
                $rows=@{}
                foreach($key in $samples.Keys){
                    $s=$samples[$key]
                    $item=@{generation=$s.Generation;health=([string]$mail.Fallback+$health);quality=[string]$s.Find('disk.read.bytes_per_second').Quality;
                        diskAccessDenied=[bool]$status.AccessDenied
                        owned=$collector.Profiles[$key].Owned.Count;sampleMs=$clock.ElapsedMilliseconds;time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()-$clock.ElapsedMilliseconds}
                    if(!$elevated -and !$status.AccessDenied -and $item.quality -ne 'Valid'){
                        $item.health+=' / Standard access. Disk tracing may require Windows administrator permission. Missing values are unknown.'
                    }
                    foreach($metric in @(@('cpu','cpu.percent',1),@('ram','ram.working_set.bytes',1GB),@('read','disk.read.bytes_per_second',1MB),@('write','disk.write.bytes_per_second',1MB))){
                        $reading=$s.Find($metric[1])
                        if($item.diskAccessDenied -and $metric[0] -in 'read','write'){$item.quality='Unavailable';continue}
                        if($reading.Quality -eq 'Valid' -and $null -ne $reading.Value){$item[$metric[0]]=$reading.Value/$metric[2]}
                    }
                    $rows[$key]=$item
                }
                $mail.Result=@{Rows=$rows;Roots=$roots;elapsed=$clock.Elapsed.TotalMilliseconds;failed=[bool]($failed -or $mail.DiskError)}
            }until($mail.Stop.WaitOne([int][Math]::Max(50.0,500.0-$clock.Elapsed.TotalMilliseconds)))
        }catch{$mail.Error='Process tree unavailable at worker line '+$_.InvocationInfo.ScriptLineNumber}
        finally{if($shared.ProfileDiskWorker){Complete-EccProfileDiskWorker $shared}}
    }
    [void]$worker.AddScript($sampleLoop.ToString()).AddArgument($moduleDir).AddArgument($mail)
    $script:treeFeed=@{Worker=$worker;Runspace=$runspace;Mail=$mail;Job=$worker.BeginInvoke()}
}
function Update-DesktopPerformance($state,$rows){
    if(!$script:treeFeed){
        if(!$rows.Count){return}
        Start-DesktopPerformance $modules
    }
    $mail=$script:treeFeed.Mail
    if($script:eccWork -is [hashtable]){
        try{
            $handoff=$mail.Handoff
            if($handoff){
                $mail.Handoff=$null
                $script:eccWork[$handoff.Name]=$handoff.Span
            }
            $work=$mail.Work
            if($work -and ![object]::ReferenceEquals($work,$script:treeFeed.LastWork)){
                $script:treeFeed.LastWork=$work
                foreach($p in $work.PSObject.Properties){
                    $script:eccWork[$p.Name]=@{calls=[int]$p.Value.calls;errors=[int]$p.Value.errors;ms=[double]$p.Value.ms}
                }
            }
            if($mail.TimingFailed){
                $script:eccWork['InstrumentationFailure']=@{calls=1;errors=1;ms=0}
                $mail.TimingFailed=$false
            }
            if('Ecc.SamplerTotals' -as [type]){
                $batch=[Ecc.SamplerTotals]::Drain()
                if($batch){foreach($key in $batch.Keys){$script:eccWork[$key]=$batch[$key]}}
            }
        }catch{$script:eccWork['InstrumentationFailure']=@{calls=1;errors=1;ms=0}}
    }
    $result=$mail.Result
    $roots=@{}
    foreach($row in $rows){
        if(!$row.online){continue}
        $key=$row.prefix
        $roots[$key]=@(foreach($kind in 'RunningServers','FikaHeadlessManagers'){
            if(!$state[$kind]){continue}
            $entry=$state[$kind][$key]
            if(!$entry){continue}
            $ticks=0L
            try{$ticks=$entry.Process.StartTime.ToUniversalTime().Ticks}catch{}
            [pscustomobject]@{Pid=[int]$entry.Pid;StartedUtc=$ticks-($ticks%10L);Kind=$kind}
        })
    }
    $mail.Roots=$roots
    if($mail.Error){
        foreach($row in $rows){$row.tree=@{health=$mail.Error;time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()}}
        return
    }
    # A newly claimed child may invalidate a different owner's previous total.
    if(!$result -or $result.Roots.Count -ne $roots.Count){return}
    foreach($key in $roots.Keys){
        $old=$result.Roots[$key]
        if(!$old -or $old.Count -ne $roots[$key].Count){return}
        for($i=0;$i -lt $old.Count;$i++){
            $a=$old[$i];$b=$roots[$key][$i]
            if($a.StartedUtc -ne $b.StartedUtc -or $a.Pid -ne $b.Pid -or $a.Kind -ne $b.Kind){return}
        }
    }
    foreach($row in $rows){
        $tree=$result.Rows[$row.prefix]
        if(!$row.online -or !$tree){continue}
        $age=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()-$tree.time
        if($age -lt 0 -or $age -gt 5000){continue}
        $row.tree=$tree;$row.cpu=$tree.cpu;$row.ram=$tree.ram
    }
}
function Stop-DesktopPerformance {
    if(!$script:treeFeed){return}
    $feed=$script:treeFeed
    [void]$feed.Mail.Stop.Set()
    try{$null=$feed.Worker.EndInvoke($feed.Job)}
    finally{$feed.Worker.Dispose();$feed.Runspace.Dispose();$feed.Mail.Stop.Dispose();$script:treeFeed=$null}
}

function Invoke-EccHardwareMonitor($key,$ownerId){
    $ErrorActionPreference='Stop'
    if(!(Test-EccMonitorAdmin)){throw 'The monitor needs administrator rights.'}
    $env:ECC_METRICS_KEY=$null
    $env:PSModulePath="$PSHOME\Modules"
    $env:PATH=[Environment]::SystemDirectory+';'+[Environment]::GetFolderPath('Windows')+';'+$PSHOME
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    $owner=[Diagnostics.Process]::GetProcessById($ownerId)
    $view=Open-EccMonitorView $key
    try{
        for($i=0;$i -lt 50 -and !$view.ReadInt32(16);$i++){[Threading.Thread]::Sleep(100)}
        if($view.ReadInt32(16) -ne $PID -or $view.ReadInt32(0) -ne $owner.Id -or
            $view.ReadInt64(8) -ne $owner.StartTime.ToUniversalTime().Ticks){throw 'Monitoring session identity mismatch.'}
        # RunAs may start with the Windows account's original TEMP and TMP.
        # The launcher must have created this directory before requesting elevation.
        $scratch=[IO.DirectoryInfo]::new((Join-Path (Split-Path $PSScriptRoot) 'Requirements\Temp'))
        for($parent=$scratch;$parent;$parent=$parent.Parent){
            if(!$parent.Exists -or ($parent.Attributes -band [IO.FileAttributes]::ReparsePoint)){
                throw 'Use the portable launcher with a local, unlinked temporary directory.'
            }
        }
        $env:TEMP=$env:TMP=$scratch.FullName
        . (Join-Path $PSScriptRoot 'WorkerTiming.ps1') -PortableRoot (Split-Path $PSScriptRoot)
        $provider=Import-Module (Join-Path $modules 'HardwareMetrics.psm1') -DisableNameChecking -PassThru
        Start-DesktopPerformance $modules
        $mail=$script:treeFeed.Mail
        $clock=[Diagnostics.Stopwatch]::StartNew()
        $next=0L
        while(!$owner.HasExited -and !$view.ReadInt32(4)){
            $view.Write(24,[datetime]::UtcNow.Ticks)
            $wire=Read-EccMetricBlock $view 64 16384 5
            if($wire -cne $previous){
                $mail.Roots=ConvertFrom-EccMonitorRoots $wire
                $previous=$wire
            }
            $result=$mail.Result
            if($result -and ![object]::ReferenceEquals($result,$sent)){
                $work=if('Ecc.SamplerTotals' -as [type]){[Ecc.SamplerTotals]::Drain()}
                if(!$work){$work=@{}}
                foreach($label in $script:eccWork.Keys){$work[$label]=$script:eccWork[$label]}
                $script:eccWork.Clear()
                $packet=@{serial=$clock.ElapsedMilliseconds;work=$work;signature=(ConvertTo-EccMonitorRoots $result.Roots)
                          rows=$result.Rows;elapsed=$result.elapsed;failed=$result.failed}
                Write-EccMetricBlock $view 65536 409600 (ConvertTo-Json -Compress -Depth 5 -InputObject $packet)
                $sent=$result
            }
            if($clock.ElapsedMilliseconds -ge $next){
                $watch=[Diagnostics.Stopwatch]::StartNew()
                try{$cpu=& $provider {Get-EccNativeCpuTemperature}}
                catch{$cpu=@{Temperature=$null;Status='Unavailable';Detail='Elevated CPU sensor read failed.'}}
                Complete-EccSpan 'Sampler.PrivilegedCpu' $watch ($cpu.Status -ne 'Ready')
                Write-EccMetricBlock $view 32768 8192 (ConvertTo-Json -Compress -InputObject $cpu)
                $next=$clock.ElapsedMilliseconds+5000
            }
            [Threading.Thread]::Sleep(250)
        }
    }finally{
        try{Stop-DesktopPerformance}
        finally{
            $view.Write(4,[int]1)
            $view.Dispose()
            $owner.Dispose()
            if($provider){$null=Complete-EccHardwareSensors}
        }
    }
}
if($MonitorKey){Invoke-EccHardwareMonitor $MonitorKey $MonitorOwner}
