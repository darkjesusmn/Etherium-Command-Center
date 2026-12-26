# Windows-only local fixtures. No game, owner file or saved profile is used.
# The optional JVM check starts a locally installed JDK with -version only.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ManagedLauncher.ps1"
$base=LocalPath (Split-Path $PSScriptRoot)
$root=LocalPath (Join-Path $base ('Backups\launch-eight-'+[guid]::NewGuid().ToString('N')))
$environment=@{}
function Assert-Fixture($test,[string]$stage){
    if(!$test){throw "Launcher fixture failed ($game) at $stage."}
}
function Test-JvmHeap {
    # Use a fixed installation root, never profile launch paths or a Java shim on PATH.
    $homeDir=LocalPath (Join-Path ([Environment]::GetFolderPath('ProgramFiles')) 'Java')
    $jdks=@()
    if([IO.Directory]::Exists($homeDir)){
        $jdks=@(Get-ChildItem -LiteralPath $homeDir -Directory | Where-Object {$_.Name -match '^jdk-\d+(\.\d+)*$' -and !($_.Attributes -band [IO.FileAttributes]::ReparsePoint)})
    }
    if(!$jdks.Count){'UNVERIFIED JVM heap readback (no local Program Files Java JDK)';return}
    $plan=Get-EccProfileMemoryPlan @{KnownGame='Minecraft';Executable='server.jar';MinRamGB=1;MaxRamGB=2}
    Assert-Fixture ($plan.JvmArguments -ceq '-Xms1G -Xmx2G' -and !$plan.Error) 'JVM probe plan'
    foreach($jdk in $jdks){
        $psi=[Diagnostics.ProcessStartInfo]::new()
        $psi.FileName=LocalPath (Join-Path $jdk.FullName 'bin\java.exe')
        $psi.Arguments=$plan.JvmArguments+' -XX:-AlwaysPreTouch -XX:-UsePerfData -XX:+PrintFlagsFinal -version'
        $psi.UseShellExecute=$false
        $psi.WorkingDirectory=$root
        $psi.CreateNoWindow=$true
        $psi.RedirectStandardOutput=$psi.RedirectStandardError=$true
        $psi.EnvironmentVariables['TEMP']=$psi.EnvironmentVariables['TMP']=$root
        $psi.EnvironmentVariables.Remove('CLASSPATH')
        $proc=[Diagnostics.Process]::Start($psi)
        try{
            $output=$proc.StandardOutput.ReadToEndAsync()
            $err=$proc.StandardError.ReadToEndAsync()
            if(!$proc.WaitForExit(15000)){$proc.Kill();throw 'Local JVM check timed out.'}
            Assert-Fixture (!$proc.ExitCode -and $output.Result -match '(?m)^\s*\w+\s+InitialHeapSize\s+[:]?=\s+1073741824\s' -and
                $output.Result -match '(?m)^\s*\w+\s+MaxHeapSize\s+[:]?=\s+2147483648\s') 'JVM effective heap flags'
            "PASS $($jdk.Name) effective initial=1GiB maximum=2GiB (-version only)"
        }finally{$proc.Dispose()}
    }
}
function Test-Probe($profile,$program,$arguments,[string[]]$expected,[bool]$batch){
    $dir=$profile.FolderPath
    $record=Join-Path $dir 'argv.txt'
    $done=Join-Path $dir 'done'
    $key=$profile.Prefix
    $state=@{Profiles=@{$key=$profile};RunningServers=@{}}
    $owner=[Ecc.PriorityLaunchJob]::StartSuspended($program,$arguments,$dir,$true,$true)
    try{
        $proc=$owner.RootProcess
        $state.RunningServers[$key]=@{Process=$proc;Pid=$proc.Id;StartTime=$proc.StartTime}
        $receipt=Set-EccLaunchedProcessPriority $proc $profile $state -TrackDefaultLaunch
        Assert-Fixture ($receipt.Applied -and $receipt.Actual -eq 'BelowNormal') 'root priority'
        Register-EccPriorityLaunchJob $state $key Server $owner
        $owner.Resume()
        $clock=[Diagnostics.Stopwatch]::StartNew()
        while(![IO.File]::Exists($record) -and !$proc.HasExited -and $clock.ElapsedMilliseconds -lt 8000){Start-Sleep -Milliseconds 20}
        Assert-Fixture ([IO.File]::Exists($record)) 'recorder startup'
        $lines=[IO.File]::ReadAllLines($record)
        Assert-Fixture ($lines.Length -eq $expected.Length+1) 'argument count'
        for($i=0;$i -lt $expected.Length;$i++){
            Assert-Fixture ($lines[$i+1] -ceq $expected[$i]) "argv[$i]"
        }
        $member=@($owner.Snapshot() | Where-Object {$_.Pid -eq [int]$lines[0]})
        Assert-Fixture ($member.Count -eq 1 -and ($member[0].Pid -ne $proc.Id) -eq $batch) 'probe identity'
        if($batch){
            Invoke-EccPriorityDescendantCycle $state -NativeJobsOnly
            Assert-Fixture ($state.ProcessPriorityStatus[$key+':ServerChildren'].Applied) 'owned child priority'
        }
        $child=[Diagnostics.Process]::GetProcessById($member[0].Pid)
        try{
            Assert-Fixture ($owner.VerifyMember($child.Id,$member[0].StartedUtc) -and $child.PriorityClass -eq 'BelowNormal') 'priority readback'
        }finally{$child.Dispose()}
        [IO.File]::WriteAllText($done,'done')
        Assert-Fixture ($proc.WaitForExit(5000) -and !$proc.ExitCode) 'normal exit'
    }finally{
        try{if($owner.Snapshot().Length){$owner.StopOwnedProcesses();[void]$owner.RootProcess.WaitForExit(5000)}}
        finally{$owner.Dispose()}
    }
}
try{
    [void][IO.Directory]::CreateDirectory($root)
    $dll=Join-Path $base 'Desktop\Host\bin\Portable\Ecc.ProfileTypes.dll'
    if([IO.File]::Exists($dll)){[void][Reflection.Assembly]::LoadFrom($dll)}
    $manager=Import-Module "$base\Modules\ProfileManager.psm1" -PassThru -DisableNameChecking
    foreach($name in 'ProcessPriority','PriorityLaunchJob','PriorityDescendants'){
        Import-Module "$base\Modules\$name.psm1" -DisableNameChecking
    }
    if(!('Ecc.ConfigFiles' -as [type])){Add-Type -Path "$base\Modules\ConfigFiles.cs"}
    # Load just the production argument builders, without initializing a server worker.
    $source=[IO.File]::ReadAllText("$base\Modules\ServerManager.psm1")
    $ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$null,[ref]$null)
    foreach($name in '_GetEccJarLaunchArguments','_GetSatisfactoryLogLaunchArgs'){
        $definition=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }
    $catalog=ConvertTo-Hashtable -Object ([IO.File]::ReadAllText("$base\Config\DefaultProfileTemplates.json") | ConvertFrom-Json)
    $probe=Join-Path $root 'probe.exe'
    $cs=Join-Path $root 'probe.cs'
    [IO.File]::WriteAllText($cs,@'
using System.IO;
class Probe {
    static int Main(string[] args) {
        using (var log = new StreamWriter("argv.tmp")) {
            log.WriteLine(System.Diagnostics.Process.GetCurrentProcess().Id);
            foreach (string arg in args) log.WriteLine(arg);
        }
        File.Move("argv.tmp","argv.txt");
        for (int i=0; i<600; i++) {
            if (File.Exists("done")) return 0;
            System.Threading.Thread.Sleep(25);
        }
        return 1;
    }
}
'@)
    & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo "/out:$probe" $cs
    Assert-Fixture ($LASTEXITCODE -eq 0) 'probe build'
    foreach($name in 'USERPROFILE','LOCALAPPDATA','APPDATA','JAVA_HOME','PATH','_JAVA_OPTIONS','JAVA_TOOL_OPTIONS','JDK_JAVA_OPTIONS'){
        $environment[$name]=[Environment]::GetEnvironmentVariable($name)
        [Environment]::SetEnvironmentVariable($name,$(if($name -notmatch 'OPTIONS$'){$root}))
    }
    Test-JvmHeap
    $targets=[ordered]@{Minecraft='server.jar';Hytale='HytaleServer.jar';Project_Zomboid='StartServer64.bat'
        '7_Days_to_Die'='7DaysToDieServer.exe';Valheim='valheim_server.exe';Palworld='PalServer.exe'
        Satisfactory='FactoryServer.exe';SPT='SPT_Runtime\SPT.Server.exe'}
    $vendorOptions=@{Valheim='-name "Vendor World" -port 1234';Palworld='-port=1234 -players=9'
        Satisfactory='-Port=1234 -ReliablePort=1235';'7DaysToDie'='-configfile=old.xml -logfile "old file.txt"'}
    Assert-Fixture ((Resolve-KnownGame 'Single_Player-Tarkov') -ceq 'SPT' -and
        (Resolve-KnownGame 'My Single Player Tarkov server') -ceq 'SPT' -and
        (Resolve-KnownGame 'Ark') -ceq 'Ark' -and (Resolve-KnownGame 'MyValheimHost') -ceq 'Valheim') 'exact and fuzzy aliases'
    foreach($id in $targets.Keys){
        $game=if($id -eq '7_Days_to_Die'){'7DaysToDie'}else{$id.Replace('_','')}
        $dir=Join-Path $root $game
        [void][IO.Directory]::CreateDirectory($dir)
        $preset=$catalog[$id]
        Assert-Fixture ((Resolve-KnownGame $preset.GameName) -ceq $game) 'template alias'
        $p=New-GameProfile -FolderPath $dir -KnownGame $game -GameName $preset.GameName -Executable $preset.Executable
        if($game -eq 'SPT'){& $manager {param($p,$preset) _ApplyDefaultProfileValues $p $preset} $p $preset}
        Assert-Fixture ($p.KnownGame -eq $game -and $p.FolderPath -eq $dir -and $p.Executable -ceq $targets[$id]) 'template target'
        Assert-Fixture ([string]$p.LaunchArgs -ceq [string]$preset.LaunchArgs -and $p.ProcessPriority -eq 'Default' -and !$p.MinRamGB -and !$p.MaxRamGB) 'shipped defaults'
        $p.ProcessPriority='BelowNormal'
        $p.EccDesktop=@{}
        $batch=$game -eq 'ProjectZomboid'
        $java=$batch -or $p.Executable -like '*.jar'
        if($java){$p.MinRamGB=2;$p.MaxRamGB=5}
        $arguments=[string]$p.LaunchArgs
        $program=Join-Path $dir 'probe.exe'
        if($batch){
            $p.LaunchArgs='-servername "New World"'
            $vendor='".\jre64\bin\java.exe" -Xms1G -Xmx3G zombie.network.GameServer -servername "Old World" -port 16261 %1 %2'
            $original=Join-Path $dir $p.Executable
            [IO.File]::WriteAllText($original,$vendor)
            $view=Invoke-DesktopLauncher $p Apply
            Assert-Fixture ($view.state -eq 'Ready' -and $view.argumentForwarding -eq 'all') 'managed copy'
            $copy=Join-Path $dir $view.managedFile
            $javaPath=Join-Path $dir 'jre64\bin\java.exe'
            [void][IO.Directory]::CreateDirectory((Split-Path $javaPath))
            [IO.File]::Copy($probe,$javaPath)
            $program=Join-Path ([Environment]::SystemDirectory) 'cmd.exe'
            $arguments='/d /s /c ""'+$copy+'" '+$p.LaunchArgs+'"'
            $expected='-Xms2G','-Xmx5G','zombie.network.GameServer','-port','16261','-servername','New World'
        }else{
            [IO.File]::Copy($probe,$program)
            Assert-Fixture ((Invoke-DesktopLauncher $p).argumentSource -eq 'direct') 'direct target'
            if($java){
                $arguments=_GetEccJarLaunchArguments $p $arguments
                $expected=if($game -eq 'Hytale'){
                    '-Xms2G','-Xmx5G','-XX:AOTCache=HytaleServer.aot','-jar','HytaleServer.jar','--assets','Assets.zip','--backup-dir','backup'
                }else{'-Xms2G','-Xmx5G','-jar','server.jar','nogui'}
            }else{
                Assert-Fixture (!(Get-EccProfileMemoryPlan $p).Supported) 'native heap unavailable'
                if($game -eq '7DaysToDie'){$arguments=$arguments.Replace('$LOGFILE',(Join-Path $dir 'output_log_dedi__fixture.txt'))}
                if($game -eq 'Satisfactory'){
                    Assert-Fixture ($p.ServerLogRoot.StartsWith($dir+'\') -and $p.ServerLogFile -ceq 'FactoryGame.log') 'log destination'
                    $arguments=_GetSatisfactoryLogLaunchArgs $p $arguments
                }
                $expected=@([regex]::Matches($arguments,'(?:[^\s"]+|"[^"]*")+') | ForEach-Object {$_.Value.Replace('"','')})
            }
        }
        Test-Probe $p $program $arguments $expected $batch
        if($vendorOptions.ContainsKey($game)){
            # Exercise cmd forwarding separately from the shipped direct launch.
            # All executables and argument values below are local fixture inputs.
            $wrapper=Join-Path $dir 'managed'
            [void][IO.Directory]::CreateDirectory($wrapper)
            [IO.File]::Copy($probe,(Join-Path $wrapper $targets[$id]))
            $p.FolderPath=$wrapper
            $p.Executable='start.bat'
            $p.LaunchArgs=$arguments
            $vendor='start "" /high .\'+$targets[$id]+' '+$vendorOptions[$game]+' -retain "Two Words" %1 %2'
            $original=Join-Path $wrapper $p.Executable
            [IO.File]::WriteAllText($original,$vendor)
            $view=Invoke-DesktopLauncher $p Apply
            Assert-Fixture ($view.state -eq 'Ready' -and $view.argumentForwarding -eq 'all') 'native wrapper'
            $copy=Join-Path $wrapper $view.managedFile
            $program=Join-Path ([Environment]::SystemDirectory) 'cmd.exe'
            $command='/d /s /c ""'+$copy+'" '+$arguments+'"'
            Test-Probe $p $program $command (@('-retain','Two Words')+$expected) $true
            $batch=$true
        }
        if($batch){
            Assert-Fixture ([IO.File]::ReadAllText($original) -ceq $vendor) 'original retained'
            Assert-Fixture ((Invoke-DesktopLauncher $p Restore).argumentSource -eq 'batch') 'original restored'
        }
        "PASS $game argv=$($expected.Length) managedBAT=$batch priority=BelowNormal heap=$(if($java){'2G/5G flags'}else{'N/A'}) ownerSample=UNVERIFIED"
    }
}finally{
    foreach($name in $environment.Keys){[Environment]::SetEnvironmentVariable($name,$environment[$name])}
    if([IO.Directory]::Exists($root) -and (Split-Path (LocalPath $root)) -eq (Join-Path $base Backups) -and (Split-Path $root -Leaf) -match '^launch-eight-[a-f0-9]{32}$'){
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}
