[CmdletBinding()]
param([switch]$Smoke,[switch]$Offline,[switch]$ShowStartup)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if ($root.StartsWith('\\')) { throw 'Open ECC from a local Windows drive.' }
$startupRequest=[guid]::NewGuid().ToString('N')
$startupParent=if($env:ECC_BOOTSTRAP_REQUEST -cmatch '\A[a-f0-9]{32}\z'){$env:ECC_BOOTSTRAP_REQUEST}else{'none'}
$startupAttempt=0
$startupStage='update-check'
$startupResult='failed'
$startupDrops=0
$storageReady=$false
$totalClock=[Diagnostics.Stopwatch]::StartNew()
$hostFolder=Join-Path $PSScriptRoot 'Host\bin\Portable'
$assembly=Join-Path $hostFolder 'Ecc.Desktop.dll'
$splash=$null
$child=$null
$ready=$null
$updateReady=if($env:ECC_UPDATE_READY -cmatch '\ALocal\\ECC-Preview-[a-f0-9]{32}\z'){$env:ECC_UPDATE_READY}
$env:ECC_UPDATE_READY=$null
# Restore and rollback launch without an installation token but still have a
# bounded worker waiting on the private readiness event. This flag never grants
# permission to skip the Pending.txt or Handoff.lock checks.
$workerRestart=[bool]($env:ECC_UPDATE_TOKEN -or $updateReady)
$updateRequest=if($workerRestart -and $env:ECC_UPDATE_REQUEST -cmatch '\A[a-f0-9]{32}\z'){$env:ECC_UPDATE_REQUEST}else{'none'}
$log=Join-Path $root 'Logs\Startup\Preview.log'
$startupClock=[Diagnostics.Stopwatch]::StartNew()
$capture=$null
$monitor=$null
$monitorAttempted=$false
$monitorDeferred=$false
$monitorDeclined=$false
function Assert-EccManualHostAvailable {
    # This check only avoids an unnecessary consent prompt. OpenHost remains
    # the exclusive admission gate if two first launches race one another.
    if($Smoke -or $workerRestart){return}
    $lease=LocalPath (Join-Path $root 'Backups\EccUpdates\Host.lock')
    try{
        [IO.File]::Open($lease,'Open','Read','ReadWrite').Dispose()
    }catch{
        $cause=$_.Exception.GetBaseException()
        if($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){return}
        if($cause -is [IO.IOException] -and ($cause.HResult -band 65535) -eq 32){
            throw 'ECC is already running or an update is holding Host.lock. Check the tray and wait for any update to finish before reopening ECC.'
        }
        throw 'Unable to check Host.lock. Check local folder permissions before reopening ECC.'
    }
}
function Assert-EccMonitorFiles {
    # Check again immediately before RunAs, even if the dashboard took time to open.
    $null=LocalPath (Join-Path $PSScriptRoot 'PerformanceBridge.ps1')
    $null=LocalPath (Join-Path $PSScriptRoot 'WorkerTiming.ps1')
    foreach($folder in 'Modules','Modules\HardwareSensors'){
        $dir=LocalPath (Join-Path $root $folder)
        foreach($file in [IO.Directory]::EnumerateFiles($dir)){
            if([IO.Path]::GetExtension($file) -in '.psm1','.ps1','.dll','.cs'){$null=LocalPath $file}
        }
    }
}
function Write-SetupLog([string]$Text) {
    if(!$storageReady){return}
    try {
        # The startup process outlives its first profile check, including
        # error and shutdown reporting. Refuse before creating even Logs.
        Assert-EccPortableStorage $root
        Assert-EccStoragePath $log
        $safeLog=LocalPath $log
        if(![string]::Equals($safeLog,"$root\Logs\Startup\Preview.log",[StringComparison]::OrdinalIgnoreCase)){throw 'Invalid startup log path.'}
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($safeLog))
        Assert-EccStoragePath $safeLog
        if((Test-EccLocalEntry $safeLog) -and (Get-Item -LiteralPath $safeLog -Force -ErrorAction Stop).LinkType){throw 'Linked startup log.'}
        $link=" request=$startupRequest parent=$startupParent attempt=$startupAttempt stage=$startupStage"
        if($updateRequest -ne 'none'){$link+=" updateRequest=$updateRequest"}
        [IO.File]::AppendAllText($safeLog,([DateTime]::Now.ToString('s')+'  '+$Text+$link+[Environment]::NewLine))
    } catch {$script:startupDrops++;[Console]::Error.WriteLine('ECC startup log unavailable. Check folder access.')}
}
function Protect-EccLauncherPipe {
    # The packaged launcher reads this process's stderr until EOF. A replacement
    # desktop must not inherit the old writer and keep the previous EXE alive.
    if (![Console]::IsErrorRedirected) { return }
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try {
        Write-SetupLog '[DEBUG] Checking ownership of the launcher error pipe.'
        if (!('Ecc.LaunchPipe' -as [type])) {
            Add-Type -Namespace Ecc -Name LaunchPipe -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError=true)]
static extern System.IntPtr GetStdHandle(int stream);
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError=true)]
static extern bool SetHandleInformation(System.IntPtr handle, uint mask, uint flags);
public static void KeepWriterLocal() {
    const int StdError = -12;
    const uint Inherit = 1;
    if (!SetHandleInformation(GetStdHandle(StdError), Inherit, 0))
        throw new System.ComponentModel.Win32Exception();
}
'@
        }
        [Ecc.LaunchPipe]::KeepWriterLocal()
        Write-SetupLog '[CONTEXT] Only this startup process retains the launcher error pipe. An update can restart ECC independently.'
    } catch {
        Write-SetupLog "[ERROR] Could not isolate the launcher error pipe ($($_.Exception.GetBaseException().GetType().Name)). An earlier launcher may remain until ECC exits. Check Task Manager before recovery."
    } finally {
        Write-SetupLog "[PERF] Launcher pipe check took $($clock.ElapsedMilliseconds) ms."
    }
}
function Assert-StartupAsset([string]$Base,[string]$Asset){
    $path=Join-Path $Base $Asset
    try{
        if(!(Test-EccLocalEntry (LocalPath $path))){$reason='missing'}
        elseif([IO.FileInfo]::new($path).Length -eq 0){$reason='empty'}
        else{return}
    }catch{$reason=Get-EccLocalFailureKind $_.Exception}
    $script:startupRemedy=if($reason -eq 'denied'){"Read access denied to $Asset. Open Properties > Security and check Read access, then click Retry."}
        else{"Required file $Asset is $reason. Restore it from the matching ECC package, then click Retry."}
    throw $script:startupRemedy
}
function Set-Stage([int]$Percent,[string]$Detail) {
    if ($splash) { $splash.Update($Percent,$Detail) }
    if (!$splash -and $Smoke) { Write-Host "$Percent% $Detail" }
    if ($capture) {Write-EccDesktopTranscript $capture stage $Percent}
}
function Initialize-EccPreviewTemp([string]$root){
    # Place compiler and runtime scratch files in this installation, including on first run.
    $portableTemp=LocalPath (Join-Path $root 'Requirements\Temp')
    [void][IO.Directory]::CreateDirectory($portableTemp)
    $null=LocalPath $portableTemp
    foreach($key in 'TEMP','TMP'){
        $value=[Environment]::GetEnvironmentVariable($key)
        if(![string]::Equals($value,$portableTemp,[StringComparison]::OrdinalIgnoreCase)){
            [Environment]::SetEnvironmentVariable("ECC_ORIGINAL_$key",$value)
            [Environment]::SetEnvironmentVariable($key,$portableTemp)
        }
    }
}
try {
    . (Join-Path $PSScriptRoot 'LocalGuards.ps1')
    $startupRemedy='Check profile paths and keep game folders separate from ECC storage. Check access to Desktop\WorkerTiming.ps1.'
    . (Join-Path $PSScriptRoot 'WorkerTiming.ps1') -StorageOnly -PortableRoot $root
    Assert-EccStoragePath $log
    Assert-EccStoragePath (Join-Path $root 'Requirements\Temp')
    $storageReady=$true
    Initialize-EccPreviewTemp $root
    Write-SetupLog "[DEBUG] Start-Preview.ps1 | Checking update state. Offline=$Offline Smoke=$Smoke."
    $startupRemedy='Open Logs\Startup\Preview.log and check the last confirmed stage before reopening ECC.'
    if (!$Smoke -and !$env:ECC_UPDATE_TOKEN) {
        $store=Join-Path $root 'Backups\EccUpdates'
        if ([IO.File]::Exists("$store\Pending.txt")) {
            $startupResult='refused'
            $startupRemedy='Update pending. Wait for the updater to finish. If interrupted, close ECC, launchers and servers. Use Recover ECC.cmd or run Tools\Recover-EccUpdate.ps1.'
            # A packaged launcher hides the console. Explain the block before the splash exists.
            if ([Environment]::UserInteractive -and [IO.File]::Exists("$root\Start ECC Preview.exe")) {
                Write-SetupLog "[ERROR] Start-Preview.ps1 | $startupRemedy"
                Add-Type -AssemblyName System.Windows.Forms
                $help=@'
ECC found an unfinished update. If the updater is running, let it finish.

If it stopped, close ECC, launchers and all game servers. Double-click Recover ECC.cmd beside Start ECC Preview.exe. If the shortcut is missing, open PowerShell in the local ECC folder and run
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tools\Recover-EccUpdate.ps1 -Verbose

Recovery checks the backup and tries to reopen ECC. A failed install can overwrite newer settings or profiles. Manual rollback restores application files only. Keep Pending.txt and the backup in place.
'@
                [void][Windows.Forms.MessageBox]::Show($help,'ECC update pending','OK','Warning')
                exit 1
            }
            throw $startupRemedy
        }
        if ([IO.File]::Exists("$store\Handoff.lock")) {
            try { [IO.File]::Open("$store\Handoff.lock",'Open','Read','None').Dispose() }
            catch {
                $startupResult='refused'
                $startupRemedy='Cannot acquire Handoff.lock. Wait for the updater to close and check folder permissions before reopening ECC.'
                throw $startupRemedy
            }
        }
    }
    $startupStage='splash'
    if (!$Smoke) { Protect-EccLauncherPipe }
    [AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',{
        param($name,$clock,$failed)
        if($name -notmatch '^Import\.[A-Za-z0-9]+$'){return}
        $component=$name.Substring(7)+'.psm1'
        Write-SetupLog "[DEBUG] $component | Startup module initialization returned."
        if($failed){Write-SetupLog "[ERROR] $component | Initialization failed. Check the desktop installation."}
        else{Write-SetupLog "[CONTEXT] $component | Loaded for desktop startup."}
        Write-SetupLog "[PERF] $component | Initialization took $($clock.ElapsedMilliseconds) ms."
    })
    Write-SetupLog "[CONTEXT] Start-Preview.ps1 | Beginning desktop startup. Offline=$Offline Smoke=$Smoke."
    . (Join-Path $PSScriptRoot 'Transcript.ps1')
    if (!$Smoke) {
        $capture=New-EccDesktopTranscript $root
        Write-EccDesktopTranscript $capture start
    }
try {
    if (!$Smoke -or $ShowStartup) {
        Add-Type -AssemblyName System.Windows.Forms,System.Drawing
        Add-Type -LiteralPath (Join-Path $PSScriptRoot 'StartingEcc.cs') -ReferencedAssemblies System.Windows.Forms,System.Drawing,System.Core
        $splash=[Ecc.PortableSplash]::new((Join-Path $root 'Config\Branding\official-ecc-logo.png'))
        $splash.StartupLog=[Action[string]]{param($line) Write-SetupLog $line}
        $splash.Start()
    }
    while ($true) {
        try {
            $startupAttempt++
            $startupStage='required-files'
            $startupResult='failed'
            $startupRemedy='Check the extracted ECC folder and click Retry.'
            Set-Stage 2 'Checking the portable ECC package'
            $startupClock.Restart()
            Write-SetupLog '[DEBUG] Start-Preview.ps1 | Checking the portable package and its required assets.'
            foreach ($asset in 'Host\bin\Portable\Ecc.Desktop.dll','Host\bin\Portable\Ecc.Desktop.runtimeconfig.json',
                'Host\bin\Portable\Ecc.Desktop.deps.json','Host\bin\Portable\Microsoft.Web.WebView2.Core.dll',
                'Host\bin\Portable\Microsoft.Web.WebView2.WinForms.dll','Host\bin\Portable\WebView2Loader.dll',
                'Web\index.html','Web\diagnostics.js','Web\desktop.js','Web\desktop.css','Web\art.js','Web\landscape.svg',
                'ProfileIdentity.ps1','ProfileVerification.ps1','ProfileDiscovery.ps1','WorkerTiming.ps1',
                'Web\performance.js','Web\performance.css',
                'Web\operations.js','Web\operations.css','ScheduleStore.ps1',
                'Web\discord.js','Web\discord.css','DiscordBridge.ps1','DiscordRules.ps1',
                'DiscordTemplates.ps1',
                'Web\layout.js','Web\window-layout.js','Web\customize.js','Web\customize.css','Web\browser-preview.js','Web\personalize.css',
                'Web\settings.js','Web\settings.css','Web\settings-preview.js','Web\settings-runtime.js','SettingsBridge.ps1',
                'Web\patch-dialogs.js','Web\patch-dialogs.css','Web\context-menus.js','Web\context-menus.css','Web\lifetime.js','Web\lifetime.css',
                'Web\agents.js','Web\agents.css','Web\images.js','DesktopImages.ps1',
                'LocalGuards.ps1','Transcript.ps1','GameToolsBridge.ps1','CommandCatalog.ps1','CommandBridge.ps1',
                'Credentials.ps1','ManagedLauncher.ps1','ProfileBridge.ps1','ConfigBridge.ps1','ServerBridge.ps1','ServerMessages.ps1','Automation.ps1','CrashPolicy.ps1','RoutinePolicy.ps1','PlayerPolicy.ps1',
                'Web\wizard.css','Web\wizard.js','Web\detect.js',
                'Web\header.js','Web\header.css','Web\icons.js','Web\windows.js','Web\tools.js',
                'Web\tools.css','Web\editors.css','Web\editors.js','Web\dashboard.js','Web\dashboard.css',
                'Web\overview-side.js','Web\overview-side.css') {
                Assert-StartupAsset $PSScriptRoot $asset
            }
            foreach ($asset in 'Modules\PortableRequirements.ps1','Modules\Transcript.psm1','Modules\TranscriptCapture.psm1','Requirements\Windows-x64.json',
                'Modules\SpawnerCatalogs.psm1','Modules\GameImages.psm1','Modules\ImageResolution.psm1','Modules\PzImagePack.cs',
                'Packaging\FirstRun\CommandCatalog.json','Config\LaunchArgCatalog.json','Config\MinecraftVanillaItemCatalog.json',
                'Config\HytaleVanillaItemCatalog.json','Config\ProjectZomboidVanillaItemCatalog.json','Config\ProjectZomboidVanillaVehicleCatalog.json') {
                Assert-StartupAsset $root $asset
            }
            # Check four maps only. The workers resolve individual thumbnails on demand.
            foreach($map in 'Minecraft\item-texture-manifest.json','Hytale\item-icon-manifest.json',
                'ProjectZomboid\item-texture-manifest.json','ProjectZomboid\vehicle-texture-manifest.json'){
                $file=[IO.FileInfo]::new("$root\Packaging\CatalogAssets\$map")
                if(!$file.Exists -or !$file.Length){
                    Write-SetupLog "[WARN] Missing artwork index $map. Tools can still use cached icons and text. Restore Packaging\CatalogAssets from the private ECC package."
                }
            }
            Write-SetupLog '[CONTEXT] Local command and spawner catalogs are present. Artwork is loaded when a tool requests it.'
            $startupStage='requirements'
            $startupRemedy='Required files checked. Verify the Windows runtime packages in Requirements and folder write access, then click Retry.'
            . (Join-Path $root 'Modules\PortableRequirements.ps1')
            $prereqClock=[Diagnostics.Stopwatch]::StartNew()
            $runtime=Initialize-EccPortableRequirements -Root $root -Offline:$Offline -SetupProgress {
                param($percent,$detail)
                Set-Stage $percent $detail
            }
            Write-SetupLog "[PERF] Start-Preview.ps1 | Prerequisite verification and repairs took $($prereqClock.ElapsedMilliseconds) ms."
            Write-SetupLog "[PERF] Package and prerequisites ready after $($startupClock.ElapsedMilliseconds) ms. Installed or repaired groups: $($runtime.Installed)"
            $startupStage='storage'
            $startupRemedy='Runtime verified. Check write access to Desktop\Host\Data and click Retry.'
            Set-Stage 81 'Preparing local browser storage'
            [void][IO.Directory]::CreateDirectory((LocalPath (Join-Path $PSScriptRoot 'Host\Data')))
            Set-Stage 88 'Checking local desktop resources'
            if ($Smoke) {
                $startupStage='smoke'
                $startupRemedy='Desktop checks failed. Inspect the WebView2 installation and rerun the local smoke check.'
                $folder=LocalPath (Join-Path $root 'Docs\eccV1.5-Phase3')
                [void][IO.Directory]::CreateDirectory($folder)
                Set-Stage 92 'Testing the local desktop'
                & $runtime.DotNet $assembly --smoke (Join-Path $folder 'Dashboard-WebView2.png')
                if ($LASTEXITCODE) { throw "WebView2 smoke test failed ($LASTEXITCODE)." }
            } else {
                if(!$workerRestart){
                    $startupStage='host-check'
                    $startupRemedy='Check that ECC is closed and the local backup folder is accessible before retrying.'
                    try{Assert-EccManualHostAvailable}
                    catch{
                        if($_.Exception.Message -like 'ECC is already running*'){$startupRemedy=$_.Exception.Message}
                        throw
                    }
                }
                if (!$monitorAttempted) {
                    $monitorAttempted=$true
                    $watch=[Diagnostics.Stopwatch]::StartNew()
                    try {
                        . (LocalPath (Join-Path $PSScriptRoot 'PerformanceBridge.ps1'))
                        # Readers inherit their private channel at process creation. The
                        # updater's deadline must never include time waiting for Windows.
                        $alreadyAdmin=Test-EccMonitorAdmin
                        if ($workerRestart -and !$alreadyAdmin) {
                            Write-SetupLog '[DEBUG] Update restart detected. Preparing the private hardware monitor channel.'
                            $monitor=New-EccMonitorChannel -PendingConsent
                            $monitorDeferred=$true
                            Write-SetupLog '[CONTEXT] ECC will request access for CPU temperature and per-server disk tracing after the restarted desktop signals readiness.'
                        } elseif (!$alreadyAdmin) {
                            Assert-EccMonitorFiles
                            Set-Stage 89 'Approve Windows access for CPU temperature and disk monitoring'
                            Write-SetupLog '[DEBUG] Requesting administrator access for the hardware monitor only.'
                            $monitor=Start-EccMonitor
                            Write-SetupLog '[CONTEXT] Started a separate hardware monitor. ECC and game servers retain normal permissions.'
                        } else {Write-SetupLog '[CONTEXT] Already elevated. Using local hardware monitoring.'}
                    } catch {
                        Write-SetupLog "[ERROR] Monitor approval declined or launch failed ($($_.Exception.GetType().Name)). Continuing with standard permissions. CPU temperature and server disk rates may be unavailable."
                    } finally {Write-SetupLog "[PERF] Hardware monitor preparation took $($watch.ElapsedMilliseconds) ms. Consent deferred=$monitorDeferred."}
                }
                Set-Stage 91 'Starting the local web server and WebView2'
                $signal=if($updateReady){$updateReady}else{'Local\ECC-Preview-'+[guid]::NewGuid().ToString('N')}
                $ready=[Threading.EventWaitHandle]::new($false,'ManualReset',$signal)
                $info=[Diagnostics.ProcessStartInfo]::new($runtime.DotNet,('"'+$assembly+'"'))
                $info.WorkingDirectory=$root
                $info.UseShellExecute=$false
                $info.CreateNoWindow=$true
                $info.RedirectStandardError=$true
                $info.EnvironmentVariables['ECC_PREVIEW_READY']=$signal
                $info.EnvironmentVariables.Remove('ECC_METRICS_KEY')
                if ($monitor) {$info.EnvironmentVariables['ECC_METRICS_KEY']=$monitor.Key}
                $startupStage='spawn'
                $startupRemedy='Desktop launch failed. Check permission to run the packaged .NET runtime before clicking Retry.'
                $child=[Diagnostics.Process]::Start($info)
                $startupStage='ready-signal'
                $startupRemedy='Desktop process started. Check Logs\Desktop for startup errors and Task Manager for an existing ECC process before retrying.'
                # Drain the pipe without retaining exception dumps or child output.
                $diagnostic=$child.StandardError.BaseStream.CopyToAsync([IO.Stream]::Null)
                Write-EccDesktopTranscript $capture spawn $child.Id
                $timer=[Diagnostics.Stopwatch]::StartNew()
                while (!$ready.WaitOne(120)) {
                    if ($child.HasExited) {
                        # The attempt handler writes the single linked incident.
                        $startupRemedy="Desktop exited with code $($child.ExitCode) before signaling ready. Open Logs\Desktop and check the last startup error before clicking Retry."
                        throw $startupRemedy
                    }
                    if ($timer.Elapsed.TotalSeconds -gt 90) {
                        $startupResult='timed-out'
                        $startupRemedy="No ready signal after 90 seconds. Desktop process $($child.Id) may still be running. Check that PID in Task Manager before retrying."
                        # Only terminate this launcher's own unready, isolated preview.
                        $child.Kill()
                        if($child.WaitForExit(5000)){
                            $startupRemedy='No ready signal after 90 seconds. The unready desktop process exited. Check Logs\Desktop for startup errors before clicking Retry.'
                        }
                        throw $startupRemedy
                    }
                }
                Write-SetupLog "[PERF] Start-Preview.ps1 | Desktop worker signaled readiness after $($timer.ElapsedMilliseconds) ms."
            }
            Set-Stage 100 'Desktop ready'
            $startupStage='ready'
            $startupResult='completed'
            Write-SetupLog '[CONTEXT] Start-Preview.ps1 | Desktop readiness confirmed.'
            break
        } catch {
            $failure=$startupRemedy
            Write-SetupLog "[ERROR] Startup failed after $($startupClock.ElapsedMilliseconds) ms. $failure"
            Write-EccDesktopTranscript $capture failed
            if ($workerRestart) { exit 1 }
            if ($Smoke -or !$splash -or ($child -and !$child.HasExited)) { throw }
            if (!$splash.Retry($failure)) { $startupResult='cancelled'; Write-SetupLog '[CONTEXT] Start-Preview.ps1 | Operator exited after startup failure.'; exit 1 }
            Write-SetupLog '[CONTEXT] Start-Preview.ps1 | Operator requested a fresh startup check.'
            Write-EccDesktopTranscript $capture retry
            if ($child) { $child.Dispose(); $child=$null }
        } finally {
            Write-SetupLog "[PERF] Start-Preview.ps1 | attemptMs=$($startupClock.ElapsedMilliseconds) result=$startupResult"
            if ($ready) { $ready.Dispose(); $ready=$null }
        }
    }
} finally {
    if ($splash) { $splash.Dispose() }
}
Write-SetupLog "[PERF] Desktop ready after $($startupClock.ElapsedMilliseconds) ms including prerequisites."
# On apply the host waits for Accepted.txt. Restores signal ordinary readiness.
# RunAs may block this launcher, but the dashboard and updater are independent.
if ($monitorDeferred -and $child -and !$child.HasExited) {
    $monitorDeferred=$false
    $env:ECC_UPDATE_TOKEN=$null
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $monitorStep='checking local monitor files'
    try {
        Assert-EccMonitorFiles
        $monitorStep='starting the hardware monitor'
        Write-SetupLog '[DEBUG] Restarted desktop ready. Requesting Windows approval for the hardware monitor only.'
        Start-EccMonitorProcess $monitor
        if($child.HasExited){
            $monitor.View.Write(4,[int]1)
            Write-SetupLog '[CONTEXT] ECC closed during approval. Stopping its hardware monitor.'
        }else{
            Write-SetupLog '[CONTEXT] Started the hardware monitor for this restarted session. ECC and game servers retain normal permissions.'
        }
    } catch {
        # Keep the stopped channel readable until exit so even late workers
        # can switch to local counters without reporting a broken connection.
        $monitorDeclined=$true
        $monitor.View.Write(4,[int]1)
        $monitor.View.Write(20,[int]0)
        $cause=$_.Exception.GetBaseException()
        $reason=if($cause -is [ComponentModel.Win32Exception] -and $cause.NativeErrorCode -eq 1223){
            'Windows approval was cancelled'
        }else{"Failed while $monitorStep ($($cause.GetType().Name))"}
        Write-SetupLog "[ERROR] $reason. The desktop signaled readiness. Local counters remain available. For CPU temperature and per-server disk tracing, reopen ECC and approve the hardware monitor."
    } finally {
        Write-SetupLog "[PERF] Post-update hardware monitor request including Windows consent took $($watch.ElapsedMilliseconds) ms."
    }
}
if ($child) {
    $lastMonitorState=''
    while (!$child.WaitForExit(5000)) {
        if($monitor -and !$monitorDeclined){
            $pulse=$monitor.View.ReadInt64(24)
            $state=if($monitor.View.ReadInt32(4) -or [datetime]::UtcNow.Ticks-$pulse -gt 200000000L){'unavailable'}else{'running'}
            if($state -ne $lastMonitorState){
                if($state -eq 'running'){Write-SetupLog '[DEBUG] Hardware monitor heartbeat confirmed.'}
                else{Write-SetupLog '[ERROR] Hardware monitor is unavailable. Windows must approve the monitor under the ECC user account. Local counters remain enabled.'}
                $lastMonitorState=$state
            }
        }
        if ($capture.Failed) {Write-EccDesktopTranscript $capture recover}
    }
    $exitCode=$child.ExitCode
    Write-EccDesktopTranscript $capture exit $exitCode
    if ($exitCode) { $startupResult='failed'; Write-SetupLog "[ERROR] Desktop exited with code $exitCode. Review Logs\Desktop for context." }
    $child.Dispose()
    exit $exitCode
}
exit 0
} catch {
    if($startupResult -eq 'completed'){$startupResult='unknown-delivery';$startupRemedy='Desktop started. Check Task Manager for ECC before attempting another launch.'}
    if(!$startupRemedy){$startupRemedy='Restore Desktop\LocalGuards.ps1 and verify read access.'}
    if(!$startupAttempt -or $startupStage -eq 'ready'){Write-SetupLog "[ERROR] Start-Preview.ps1 | $startupRemedy"}
    throw $startupRemedy
} finally {
    Write-SetupLog "[CONTEXT] Start-Preview.ps1 | Desktop startup and session result=$startupResult."
    Write-SetupLog "[PERF] Start-Preview.ps1 | totalMs=$($totalClock.ElapsedMilliseconds) retries=$([Math]::Max(0,$startupAttempt-1)) queueMs=0 skipped=0 drops=$startupDrops including session."
    if ($monitor) {Stop-EccMonitor $monitor}
    if ($capture) {Stop-EccDesktopTranscript $capture}
    [AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',$null)
}
