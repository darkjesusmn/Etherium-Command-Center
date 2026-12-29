using System.Diagnostics;
using System.Net.NetworkInformation;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace Ecc.Desktop;

// One dedicated sampling thread owns the ECC PDH reader from construction to disposal.
// Slow hardware discovery is isolated from both the 500 ms sample and the UI.
internal sealed class PerformanceSampler(string root) : IDisposable
{
    private const double MiB=1024d*1024, GiB=MiB*1024;
    private readonly PerformanceCounterReader counters=new(new NativePerformanceCounterApi());
    private readonly Dictionary<string,string> health=new();
    private readonly Dictionary<string,(long rx,long tx,long ticks)> previous=new();
    private DriveInfo[] volumes=[];
    private long scanAfter;
    private Process? sensors;
    private Task<string?>? pending;
    private long requested,refreshAfter,received;
    private Hardware? hardware;
    private static int sensorRequest;
    private string sensorArea="";

    private void Report(string area,string state,bool error=false)
    {
        if(health.GetValueOrDefault(area)==state)return;
        health[area]=state;
        DesktopTrace.Log(error?"ERROR":"CONTEXT","Performance · "+area,state);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Memory
    {
        public uint Size,Load;
        public ulong Total,Available,TotalPage,FreePage,TotalVirtual,FreeVirtual,Extended;
    }
    [DllImport("kernel32.dll",SetLastError=true)]
    private static extern bool GlobalMemoryStatusEx(ref Memory memory);
    [DllImport("kernel32.dll")]
    private static extern bool GetSystemTimes(out long idle,out long kernel,out long user);
    private (long idle,long total)? lastCpu;

    // Some restricted Windows accounts can read kernel times but cannot open PDH.
    // Keep this delta warm so a missing counter does not cause a false zero.
    private double? Processor(double? pdh)
    {
        if(!GetSystemTimes(out var idle,out var kernel,out var user)){lastCpu=null;return pdh;}
        long total=kernel+user;
        var previousCpu=lastCpu;
        lastCpu=(idle,total);
        if(pdh.HasValue||previousCpu is not { } prior||total<=prior.total||idle<prior.idle)return pdh;
        return Math.Clamp(100d*(1d-(double)(idle-prior.idle)/(total-prior.total)),0,100);
    }

    private (double?,double?) Network()
    {
        double incoming=0,outgoing=0;
        int sampled=0,failed=0;
        var current=new HashSet<string>();
        try
        {
            foreach(var nic in NetworkInterface.GetAllNetworkInterfaces())
            {
                if(nic.OperationalStatus!=OperationalStatus.Up ||
                    nic.NetworkInterfaceType is NetworkInterfaceType.Loopback or NetworkInterfaceType.Tunnel)continue;
                try
                {
                    var stats=nic.GetIPStatistics();
                    long now=Stopwatch.GetTimestamp(),rx=stats.BytesReceived,tx=stats.BytesSent;
                    current.Add(nic.Id);
                    if(previous.TryGetValue(nic.Id,out var old) && now>old.ticks && rx>=old.rx && tx>=old.tx)
                    {
                        double scale=Stopwatch.Frequency/((now-old.ticks)*MiB);
                        incoming+=(rx-old.rx)*scale;
                        outgoing+=(tx-old.tx)*scale;
                        sampled++;
                    }
                    previous[nic.Id]=(rx,tx,now);
                }
                catch(NetworkInformationException){failed++;}
            }
            foreach(var id in previous.Keys.Where(id=>!current.Contains(id)).ToArray())previous.Remove(id);
            Report("Network",$"Tracking {current.Count} active interfaces. {failed} statistics queries failed.",failed!=0);
        }
        catch(Exception e)
        {
            previous.Clear();
            Report("Network",$"Adapter statistics unavailable ({e.GetType().Name}).",true);
            return (null,null);
        }
        return sampled>0?(incoming,outgoing):(null,null);
    }

    public object Sample()
    {
        long now=Environment.TickCount64;
        if(now>=scanAfter)
        {
            scanAfter=now+15000;
            try
            {
                volumes=DriveInfo.GetDrives().Where(d=>d.DriveType==DriveType.Fixed).ToArray();
                Report("Disks",$"Discovered {volumes.Length} fixed local volumes.");
            }
            catch(Exception e){Report("Disks",$"Volume scan failed ({e.GetType().Name}). Retrying in 15 seconds.",true);}
        }
        var readings=new Dictionary<string,double?>();
        try
        {
            counters.ConfigureDrives(volumes.Select(d=>d.Name).ToArray());
            var samples=counters.Sample();
            foreach(var counter in samples)readings[counter.Metric]=counter.Value;
            int missing=samples.Count(c=>c.State==CounterReadingState.Unavailable);
            Report("Counters",missing==0?"ECC processor and disk counters initialized.":
                $"{missing} of {samples.Length} processor or disk counters unavailable. Missing readings are omitted.",missing!=0);
        }
        catch(Exception e){Report("Counters",$"ECC performance counters failed ({e.GetType().Name}). Retrying next sample.",true);}
        now=Environment.TickCount64;
        PollHardware(now);
        var h=now-received is >=0 and <=20000?hardware:null;
        // A CPU reading published by the optional monitor can be older than the
        // rest of this packet. Preserve the monitor's original 16 second limit.
        if(h?.MonitorCpuAgeMs is long prior && (prior<0 || prior>16000-(now-received)))
            h=h with {CpuTemperature=null,CpuStatus="Stale",CpuSource=null,CpuDetail=null};
        var disks=new List<object>();
        foreach(var volume in volumes)
        {
            string drive=volume.Name[..2],key="disk."+drive+".";
            try
            {
                double free=volume.TotalFreeSpace/GiB,total=volume.TotalSize/GiB;
                if(total<=0 || free<0 || free>total)throw new InvalidDataException();
                var label=h?.Labels?.Drives?.GetValueOrDefault(drive);
                disks.Add(new {drive,free,total,mediaType=label?.MediaType,busType=label?.BusType,
                    busy=readings.GetValueOrDefault(key+"busy.percent"),
                    read=readings.GetValueOrDefault(key+"read.bytes_per_second")/MiB,
                    write=readings.GetValueOrDefault(key+"write.bytes_per_second")/MiB});
                Report(drive,"Local disk capacity is available.");
            }
            catch(Exception e){Report(drive,$"Local disk unavailable ({e.GetType().Name}).",true);}
        }
        var memory=new Memory{Size=(uint)Marshal.SizeOf<Memory>()};
        bool valid=GlobalMemoryStatusEx(ref memory)&&memory.Total>0&&memory.Available<=memory.Total;
        Report("RAM",valid?"Physical memory counters ready.":"Windows physical memory query failed.",!valid);
        var (networkIn,networkOut)=Network();
        var cpuCounter=readings.GetValueOrDefault("cpu.percent");
        var cpu=Processor(cpuCounter);
        return new {
            cpu,cpuName=h?.Labels?.CpuName,cpuSource=cpuCounter.HasValue?"Windows PDH":cpu.HasValue?"Windows GetSystemTimes":"Unavailable",
            cpuTemp=h?.CpuTemperature,cpuTempStatus=h==null && hardware!=null?"Stale":h?.CpuStatus,cpuTempSource=h?.CpuSource,cpuDetail=h?.CpuDetail,
            hardwareAgeMs=hardware==null?(long?)null:now-received,
            hardwareStatus=hardware==null?"Unavailable":h==null?"Stale":"Fresh",
            cpuTempAgeMs=h?.CpuTemperature==null?(long?)null:now-received+(h.MonitorCpuAgeMs??0),
            ramSpeedMts=h?.Labels?.RamSpeedMts,ramType=h?.Labels?.RamType,ramSpeedSource=h?.Labels?.RamSpeedSource,
            ramTimings=h?.Labels?.RamTimings,ramAvailable=valid?memory.Available/GiB:(double?)null,
            ram=valid?(memory.Total-memory.Available)/GiB:(double?)null,ramTotal=valid?memory.Total/GiB:(double?)null,
            gpu=h?.GpuUsage,gpuTemp=h?.GpuTemperature,gpuName=h?.GpuName,gpuSource=h?.Source,
            gpuClockMhz=h?.GpuClockMhz,vramClockMhz=h?.VramClockMhz,
            vram=h?.VramUsedGB,vramTotal=h?.VramTotalGB,networkIn,networkOut,disks
        };
    }

    private sealed record DiskLabel(string? MediaType,string? BusType);
    private sealed record HardwareLabels(string? CpuName,int? RamSpeedMts,Dictionary<string,DiskLabel?>? Drives,int FailedQueries,
        string? RamType=null,string? RamSpeedSource=null,string? RamTimings=null);
    private sealed record Hardware(double? CpuTemperature,double? GpuUsage,double? GpuTemperature,
        double? VramUsedGB,double? VramTotalGB,string? GpuName,string? CpuStatus,string? CpuSource,string? Source,string? CpuDetail,
        HardwareLabels? Labels,double? GpuClockMhz,double? VramClockMhz,string? MonitorRead,long? MonitorCpuAgeMs=null);

    private static Hardware NormalizeHardware(Hardware sample)
    {
        // Missing driver values can arrive as numeric zero. Preserve genuine
        // zero utilization and memory use, including a full idle interval.
        var cpu=sample.CpuStatus=="Ready" && sample.CpuTemperature is >0 and <150;
        var labels=sample.Labels;
        if(labels?.RamSpeedMts is <=0 or >=65535)labels=labels with {RamSpeedMts=null,RamSpeedSource=null};
        return sample with {
            CpuTemperature=cpu?sample.CpuTemperature:null,
            CpuStatus=!cpu && sample.CpuStatus=="Ready"?"Unavailable":sample.CpuStatus,
            CpuSource=cpu?sample.CpuSource:null,
            GpuUsage=sample.GpuUsage is >=0 and <=100?sample.GpuUsage:null,
            GpuTemperature=sample.GpuTemperature is >0 and <150?sample.GpuTemperature:null,
            GpuClockMhz=sample.GpuClockMhz is >0?sample.GpuClockMhz:null,
            VramClockMhz=sample.VramClockMhz is >0?sample.VramClockMhz:null,
            VramTotalGB=sample.VramTotalGB is >0?sample.VramTotalGB:null,
            VramUsedGB=sample.VramUsedGB is >=0 && (sample.VramTotalGB==null ||
                sample.VramTotalGB>0 && sample.VramUsedGB<=sample.VramTotalGB)?sample.VramUsedGB:null,
            Labels=labels
        };
    }

    // Keep the native sensor wrappers on one PowerShell owner. The only input is a
    // sample trigger. Never pass paths, user commands or driver setup requests over stdin.
    private const string SensorScript="""
        $ErrorActionPreference='Stop'
        $WarningPreference='SilentlyContinue'
        [Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
        . (Join-Path $env:ECC_SENSOR_ROOT 'Desktop\WorkerTiming.ps1')
        if($env:ECC_METRICS_KEY){. (Join-Path $env:ECC_SENSOR_ROOT 'Desktop\PerformanceBridge.ps1')}
        Import-Module (Join-Path $env:ECC_SENSOR_ROOT 'Modules\HardwareMetrics.psm1') -DisableNameChecking
        try {
            while($null -ne [Console]::ReadLine()){
                $readState=$null
                $cpu=if($env:ECC_METRICS_KEY){Read-EccMonitorCpu $env:ECC_METRICS_KEY ([ref]$readState)}
                $sample=Get-EccHardwareSnapshot -MonitorCpu $cpu -IncludeLabels | Select-Object CpuTemperature,GpuUsage,GpuTemperature,VramUsedGB,VramTotalGB,GpuName,CpuStatus,CpuSource,Source,CpuDetail,Labels,GpuClockMhz,VramClockMhz
                if($cpu -and $cpu.Status -eq 'Ready' -and $sample.CpuSource -eq $cpu.Source){
                    Add-Member -InputObject $sample NoteProperty MonitorCpuAgeMs $cpu.MonitorAgeMs
                }
                if($script:eccWork.Count){Add-Member -InputObject $sample -MemberType NoteProperty -Name work -Value $script:eccWork}
                if($readState){Add-Member -InputObject $sample NoteProperty MonitorRead $readState}
                [Console]::WriteLine((ConvertTo-Json -Depth 5 -Compress -InputObject $sample))
                $script:eccWork.Clear()
            }
        }finally{$null=Complete-EccHardwareSensors}
        """;

    private Process OpenSensors()
    {
        string system=Environment.SystemDirectory;
        var info=new ProcessStartInfo(Path.Combine(system,@"WindowsPowerShell\v1.0\powershell.exe")){
            UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=system,RedirectStandardInput=true,
            RedirectStandardOutput=true,StandardOutputEncoding=Encoding.UTF8,RedirectStandardError=true
        };
        info.Environment["ECC_SENSOR_ROOT"]=root;
        info.Environment["PATH"]=system+";"+Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),@"NVIDIA Corporation\NVSMI");
        foreach(var arg in new[]{"-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-Command",SensorScript})info.ArgumentList.Add(arg);
        var process=Process.Start(info)??throw new InvalidOperationException();
        _=process.StandardError.BaseStream.CopyToAsync(Stream.Null);
        return process;
    }

    private void PollHardware(long now)
    {
        try
        {
            if(pending!=null)
            {
                if(now-requested>12000)throw new TimeoutException();
                if(!pending.IsCompleted)return;
                string line=pending.GetAwaiter().GetResult()??throw new EndOfStreamException();
                pending=null;
                hardware=NormalizeHardware(JsonSerializer.Deserialize<Hardware>(line)??throw new InvalidDataException());
                if(line.Contains("\"work\"",StringComparison.Ordinal)){
                    using var packet=JsonDocument.Parse(line);
                    DesktopTrace.Spans(packet.RootElement,sensorArea,false);
                }
                if(hardware.MonitorRead is {} state){
                    // The elevated monitor is optional. Retain the local provider's
                    // result and report a corrupt publication once per episode.
                    bool repeat=health.GetValueOrDefault("Monitor")==state;
                    health["Monitor"]=state;
                    DesktopTrace.Known("CONTEXT",sensorArea,state switch {
                        "read"=>"PerformanceBridge.ps1 read the published CPU sensor snapshot. The hardware worker checked local readings.",
                        "invalid"=>"PerformanceBridge.ps1 rejected an invalid CPU snapshot. Only local readings can be used.",
                        _=>"No fresh monitor snapshot was available. The hardware worker checked local readings."
                    });
                    if(!repeat && state=="invalid")DesktopTrace.MonitorError(sensorArea,
                        "PerformanceBridge.ps1 expected a CPU sensor record and received invalid data. Open Performance and check CPU temperature after the next refresh. If it stays unavailable, run Check CPU Sensors.bat on the host.");
                }
                received=requested;
                string guidance=hardware.CpuStatus switch{
                    "Ready"=>"",
                    "NeedsDriver"=>" Install the signed PawnIO sensor driver from ECC on the host.",
                    "CpuNotDetected"=>" PawnIO is installed but no CPU sensor was discovered. Run Check CPU Sensors.bat on the host.",
                    "FxSensorUnavailable" when hardware.CpuDetail?.StartsWith("AMD FX-8350: ",StringComparison.Ordinal)==true=>" "+hardware.CpuDetail,
                    "CleanupPending"=>" Waiting for the previous CPU sensor reader to close.",
                    _=>" No valid CPU reading. Run Check CPU Sensors.bat on the host."
                };
                Report("Sensors",$"CPU temperature status {hardware.CpuStatus}.{guidance} GPU provider {hardware.Source}.",hardware.CpuStatus!="Ready");
                var labels=hardware.Labels;
                var identified=volumes.Count(d=>labels?.Drives?.GetValueOrDefault(d.Name[..2]) is { MediaType:not null, BusType:not null });
                static string State(bool known)=>known?"available":"unavailable";
                Report("Hardware details",$"Processor model {State(labels?.CpuName!=null)}, RAM type {State(labels?.RamType!=null)}, RAM speed {State(labels?.RamSpeedMts!=null)}, timings {State(labels?.RamTimings!=null)}. "+
                    $"Media and interface identified for {identified} of {volumes.Length} volumes. "+
                    $"GPU clock {State(hardware.GpuClockMhz!=null)}, VRAM clock {State(hardware.VramClockMhz!=null)}. "+
                    $"{labels?.FailedQueries??0} hardware identification queries failed.",labels?.FailedQueries>0);
                DesktopTrace.Known("PERF",sensorArea,"Hardware probe and collection including the wait for the next sampler poll. No retries.",now-requested);
            }
            if(now<refreshAfter)return;
            sensorArea=$"Performance · Sensors · request {Interlocked.Increment(ref sensorRequest)}";
            requested=now;
            DesktopTrace.Known("DEBUG",sensorArea,"Attempt 1. Requested a CPU and GPU snapshot on the isolated hardware worker.");
            if(sensors==null){
                DesktopTrace.Log("DEBUG","Performance · Sensors","Starting the hardware worker. Refreshing clocks and temperatures every five seconds and hardware labels every minute.");
                sensors=OpenSensors();
            }
            sensors.StandardInput.WriteLine("sample");
            pending=sensors.StandardOutput.ReadLineAsync();
            refreshAfter=now+5000;
        }
        catch(Exception e)
        {
            hardware=null;
            refreshAfter=now+30000;
            var reason=e switch {
                TimeoutException=>"No reply within 12 seconds.",
                JsonException or InvalidDataException=>"Invalid snapshot reply.",
                EndOfStreamException=>"The worker closed before its reply.",
                _ when sensors==null=>"Could not start the hardware worker.",
                _=>"Hardware worker communication failed."
            };
            DesktopTrace.Known("CONTEXT",sensorArea,"Discarded the unconfirmed snapshot. Retrying in 30 seconds.");
            if(health.GetValueOrDefault("Sensors")!=reason)
                DesktopTrace.MonitorError(sensorArea,reason+" Open Performance and check the next sensor refresh in 30 seconds. Run Check CPU Sensors.bat if readings stay unavailable.");
            health["Sensors"]=reason;
            DesktopTrace.Known("PERF",sensorArea,"Failed hardware probe including wait for reply. One snapshot skipped.",Math.Max(0,now-requested));
            CloseSensors();
        }
    }

    private void CloseSensors()
    {
        pending=null;
        if(sensors==null)return;
        try
        {
            sensors.StandardInput.Close();
            if(!sensors.WaitForExit(1000))sensors.Kill(entireProcessTree:true);
        }
        catch(Exception e){Report("Shutdown",$"Could not confirm hardware worker exit ({e.GetType().Name}).",true);}
        finally{sensors.Dispose();sensors=null;}
    }

    public void Dispose()
    {
        CloseSensors();
        try{counters.Dispose();}
        catch(Exception e){Report("Counters",$"ECC counter cleanup failed ({e.GetType().Name}).",true);}
    }
}
