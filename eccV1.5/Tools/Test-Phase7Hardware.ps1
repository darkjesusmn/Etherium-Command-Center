# Deterministic module fixtures. Never open a driver, start a helper or query actual hardware.
$ErrorActionPreference='Stop'
$module=Import-Module (Join-Path (Split-Path $PSScriptRoot) 'Modules\HardwareMetrics.psm1') -Force -PassThru -DisableNameChecking
try{
    & $module {
        $script:identityQueries=0
        $script:restricted=$false
        $script:speeds=@(5600,5600)
        $script:timings=foreach($name in 'CL','tRCD','tRP','tRAS'){
            [pscustomobject]@{Parent='/ram/0';SensorType='Factor';Name=$name;Value=@{CL=18;tRCD=21;tRP=22;tRAS=42}[$name]}
        }
        $script:clock=1880
        $script:nvidiaRow=$null
        function Get-ItemProperty {
            param($LiteralPath,$Name,$ErrorAction)
            if($Name -ne 'ProcessorNameString'){throw 'Unexpected registry read'}
            @{ProcessorNameString='  Backup   CPU  '}
        }
        function Get-CimInstance {
            param($ClassName,$Namespace,$Property,$OperationTimeoutSec,$ErrorAction)
            if($OperationTimeoutSec -ne 1){throw 'Unbounded CIM read'}
            if($ClassName -eq 'Sensor'){
                if($Namespace -eq 'root\LibreHardwareMonitor'){
                    $script:timings
                    [pscustomobject]@{Parent='/intelcpu/0';SensorType='Temperature';Name='CPU Package';Value=62}
                }else{
                    [pscustomobject]@{Parent='/gpu-b/0';SensorType='Clock';Name='GPU Core';Value=900}
                    [pscustomobject]@{Parent='/gpu-a/0';SensorType='Clock';Name='GPU Core';Value=$script:clock}
                    [pscustomobject]@{Parent='/gpu-a/0';SensorType='Clock';Name='GPU Memory';Value=1275}
                    [pscustomobject]@{Parent='/gpu-a/0';SensorType='Clock';Name='GPU Memory Effective';Value=10200}
                }
                return
            }
            $script:identityQueries++
            if($script:restricted){throw 'CIM access denied'}
            switch($ClassName){
                Win32_Processor { @{Name='  Fixture   CPU '}; @{Name='Fixture CPU'} }
                Win32_PhysicalMemory { foreach($speed in $script:speeds){@{ConfiguredClockSpeed=$speed;Speed=6400;SMBIOSMemoryType=34}} }
                MSFT_PhysicalDisk {
                    @{UniqueId='private-2';MediaType=3}
                    @{UniqueId='private-1';MediaType=4}
                    @{UniqueId='private-3';MediaType=4}
                    @{UniqueId='private-3';MediaType=3}
                }
                MSFT_Disk {
                    @{Number=0;UniqueId='private-1';BusType=17}
                    @{Number=1;UniqueId='private-2';BusType=11}
                    @{Number=2;UniqueId='private-3';BusType=7}
                }
                MSFT_Partition {
                    @{DriveLetter=[char]'c';DiskNumber=0}
                    @{DriveLetter='D';DiskNumber=1}
                    @{DriveLetter='E';DiskNumber=2}
                    @{DriveLetter='F';DiskNumber=99}
                    @{DriveLetter='F';DiskNumber=0}
                    @{DriveLetter='G';DiskNumber=1}
                    @{DriveLetter='G';DiskNumber=$null}
                    @{DriveLetter=[char]0;DiskNumber=0}
                }
            }
        }
        function Get-Command {
            param($Name,$CommandType,$ErrorAction)
            if($script:nvidiaRow){@{Source='fixture.exe'}}
        }
        function New-Object {
            param($TypeName)
            if($TypeName -ne 'System.Diagnostics.Process'){throw 'Unexpected helper'}
            $stream=[pscustomobject]@{}
            $stream | Add-Member ScriptMethod ReadToEndAsync { [Threading.Tasks.Task]::FromResult([string]$script:nvidiaRow) }
            $process=[pscustomobject]@{StartInfo=@{};StandardOutput=$stream;StandardError=$stream}
            $process | Add-Member ScriptMethod Start { $script:arguments=$this.StartInfo.Arguments; $true }
            $process | Add-Member ScriptMethod WaitForExit { $true }
            $process | Add-Member ScriptMethod get_ExitCode { 0 }
            $process | Add-Member ScriptMethod Dispose {}
            $process
        }
        function Read-Fixture { Get-EccHardwareSnapshot -IncludeLabels -MonitorCpu @{Status='Unavailable'} }

        $first=Read-Fixture
        $labels=$first.Labels
        if($labels.RamType -ne 'DDR5' -or $labels.RamSpeedSource -ne 'Configured' -or $labels.RamTimings -ne '18-21-22-42'){throw 'RAM metadata'}
        $script:timings[0].Value=18.5
        if(Get-EccRamTimings $script:timings){throw 'Fractional timing'}
        $script:timings[0].Value=18
        $script:timings[0].Parent='/ram/1'
        if((Read-Fixture).Labels.RamTimings){throw 'Cross-parent or stale timings'}
        $ram=@{}
        Set-EccRamLabels $ram @(@{ConfiguredClockSpeed=65535;Speed=3733;SMBIOSMemoryType=26},@{ConfiguredClockSpeed=0;Speed=3733;MemoryType=24})
        if($ram.RamType -ne 'Mixed' -or $ram.RamSpeedSource -ne 'Rated' -or $ram.RamSpeedMts -ne 3733){throw 'Rated RAM fallback'}
        $ram=@{}
        Set-EccRamLabels $ram @(@{ConfiguredClockSpeed=0;Speed=65535;SMBIOSMemoryType=2})
        if($ram.Count){throw 'Unknown RAM'}
        if($labels.FailedQueries -or $labels.CpuName -cne 'Fixture CPU' -or $labels.RamSpeedMts -ne 5600){throw 'Configured CPU/RAM labels'}
        $drives=$labels.Drives
        if($drives.Count -ne 5 -or $drives['C:'].BusType -ne 'NVMe' -or $drives['C:'].MediaType -ne 'SSD' -or
            $drives['D:'].BusType -ne 'SATA' -or $drives['D:'].MediaType -ne 'HDD'){throw 'Selected drive mapping'}
        if($null -ne $drives['E:'].MediaType -or $drives['E:'].BusType -ne 'USB' -or $drives['F:'] -or $drives['G:']){throw 'Ambiguous disk identity'}
        if(($labels | ConvertTo-Json -Depth 5) -match 'private-|UniqueId'){throw 'Storage identifier escaped'}
        if($first.CpuTemperature -ne 62 -or $first.GpuClockMhz -ne 1880 -or $first.VramClockMhz -ne 1275){throw 'Split providers or effective rate'}
        $script:clock=900
        if((Read-Fixture).GpuClockMhz -ne 900 -or $script:identityQueries -ne 5){throw 'Cached clock or repeated identity discovery'}
        $script:clock=[double]::PositiveInfinity
        $script:LabelsExpire=0
        $script:speeds=@(5600,5200)
        $next=Read-Fixture
        if($next.Labels.RamSpeedSource -ne 'Mixed'){throw 'Mixed configured rates'}
        if($null -ne $next.GpuClockMhz -or $null -ne $next.Labels.RamSpeedMts -or $script:identityQueries -ne 10){throw 'Invalid clock, mixed RAM or expiry'}
        $script:restricted=$true
        $script:LabelsExpire=0
        $script:nvidiaRow='Fixture GPU,30,62,2048,8192,2130,N/A'
        $next=Read-Fixture
        if($next.Labels.CpuName -ne 'Backup CPU' -or $next.Labels.FailedQueries -ne 4 -or $next.Labels.Drives.Count){throw 'CIM denial or stale disk'}
        if($script:arguments -notlike '*clocks.current.graphics,clocks.current.memory*' -or
            $next.GpuClockMhz -ne 2130 -or $null -ne $next.VramClockMhz){throw 'NVIDIA adapter takeover or missing memory clock'}
        $script:nvidiaRow='Fixture GPU,30,62,2048,8192,840,405'
        if((Read-Fixture).VramClockMhz -ne 405){throw 'NVIDIA memory clock scale'}
        $legacy=Get-EccHardwareSnapshot -MonitorCpu @{Status='Unavailable'}
        if($legacy.PSObject.Properties['Labels'] -or $script:arguments -like '*clocks*'){throw 'Legacy sampler changed'}
        'PASS cached identity, restricted CPU fallback, configured RAM, disk association and ambiguity, provider isolation, clock refresh, NVIDIA and legacy requests'
    }
}finally{Remove-Module $module -Force}
