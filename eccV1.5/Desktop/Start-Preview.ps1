[CmdletBinding()]
param([switch]$Smoke,[switch]$Offline,[switch]$ShowStartup)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if ($root.StartsWith('\\')) { throw 'Open ECC from a local Windows drive.' }
if (!$Smoke -and !$env:ECC_UPDATE_TOKEN) {
    $store=Join-Path $root 'Backups\EccUpdates'
    if ([IO.File]::Exists("$store\Pending.txt")) { throw 'Update in progress or interrupted. If ECC has exited, run Tools\Recover-EccUpdate.ps1.' }
    if ([IO.File]::Exists("$store\Handoff.lock")) {
        try { [IO.File]::Open("$store\Handoff.lock",'Open','Read','None').Dispose() }
        catch { throw 'An ECC update is already in progress. Wait for it to finish.' }
    }
}
$hostFolder=Join-Path $PSScriptRoot 'Host\bin\Portable'
$assembly=Join-Path $hostFolder 'Ecc.Desktop.dll'
$splash=$null
$child=$null
$ready=$null
$log=Join-Path $root 'Logs\Startup\Preview.log'
$startupClock=[Diagnostics.Stopwatch]::StartNew()
$capture=$null
$monitor=$null
$monitorAttempted=$false
function Write-SetupLog([string]$Text) {
    try {
        $safeLog=LocalPath $log
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($safeLog))
        [IO.File]::AppendAllText($safeLog,([DateTime]::Now.ToString('s')+'  '+$Text+[Environment]::NewLine))
    } catch {[Console]::Error.WriteLine('ECC startup log unavailable. Check folder access.')}
}
function Set-Stage([int]$Percent,[string]$Detail) {
    if ($splash) { $splash.Update($Percent,$Detail) }
    if (!$splash -and $Smoke) { Write-Host "$Percent% $Detail" }
    if ($capture) {Write-EccDesktopTranscript $capture stage $Percent}
}
try {
    . (Join-Path $PSScriptRoot 'LocalGuards.ps1')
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
                $file=[IO.FileInfo]::new((Join-Path $PSScriptRoot $asset))
                if (!$file.Exists -or !$file.Length) { throw "Restore Desktop\$asset from the ECC package, then retry." }
            }
            foreach ($asset in 'Modules\PortableRequirements.ps1','Modules\Transcript.psm1','Modules\TranscriptCapture.psm1','Requirements\Windows-x64.json',
                'Modules\SpawnerCatalogs.psm1','Modules\GameImages.psm1','Modules\ImageResolution.psm1','Modules\PzImagePack.cs',
                'Packaging\FirstRun\CommandCatalog.json','Config\LaunchArgCatalog.json','Config\MinecraftVanillaItemCatalog.json',
                'Config\HytaleVanillaItemCatalog.json','Config\ProjectZomboidVanillaItemCatalog.json','Config\ProjectZomboidVanillaVehicleCatalog.json') {
                $file=[IO.FileInfo]::new((Join-Path $root $asset))
                if (!$file.Exists -or !$file.Length) { throw "Restore $asset from the ECC package, then retry." }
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
            . (Join-Path $root 'Modules\PortableRequirements.ps1')
            $prereqClock=[Diagnostics.Stopwatch]::StartNew()
            $runtime=Initialize-EccPortableRequirements -Root $root -Offline:$Offline -SetupProgress {
                param($percent,$detail)
                Set-Stage $percent $detail
            }
            Write-SetupLog "[PERF] Start-Preview.ps1 | Prerequisite verification and repairs took $($prereqClock.ElapsedMilliseconds) ms."
            Write-SetupLog "[PERF] Package and prerequisites ready after $($startupClock.ElapsedMilliseconds) ms. Installed or repaired groups: $($runtime.Installed)"
            Set-Stage 81 'Preparing local browser storage'
            [void][IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot 'Host\Data'))
            Set-Stage 88 'Checking local desktop resources'
            if ($Smoke) {
                $folder=Join-Path $root 'Docs\eccV1.5-Phase3'
                [void][IO.Directory]::CreateDirectory($folder)
                Set-Stage 92 'Testing the local desktop'
                & $runtime.DotNet $assembly --smoke (Join-Path $folder 'Dashboard-WebView2.png')
                if ($LASTEXITCODE) { throw "WebView2 smoke test failed ($LASTEXITCODE)." }
            } else {
                if (!$monitorAttempted) {
                    $monitorAttempted=$true
                    $watch=[Diagnostics.Stopwatch]::StartNew()
                    try {
                        . (LocalPath (Join-Path $PSScriptRoot 'PerformanceBridge.ps1'))
                        if (!(Test-EccMonitorAdmin)) {
                            $null=LocalPath (Join-Path $PSScriptRoot 'WorkerTiming.ps1')
                            foreach($folder in 'Modules','Modules\HardwareSensors'){
                                $dir=LocalPath (Join-Path $root $folder)
                                foreach($file in [IO.Directory]::EnumerateFiles($dir)){
                                    if([IO.Path]::GetExtension($file) -in '.psm1','.ps1','.dll','.cs'){$null=LocalPath $file}
                                }
                            }
                            Set-Stage 89 'Approve Windows access for CPU temperature and disk monitoring'
                            Write-SetupLog '[DEBUG] Requesting administrator access for the hardware monitor only.'
                            $monitor=Start-EccMonitor
                            Write-SetupLog '[CONTEXT] Started a separate hardware monitor. ECC and game servers retain normal permissions.'
                        } else {Write-SetupLog '[CONTEXT] Already elevated. Using local hardware monitoring.'}
                    } catch {
                        Write-SetupLog "[ERROR] Monitor approval declined or launch failed ($($_.Exception.GetType().Name)). Continuing with standard permissions. CPU temperature and server disk rates may be unavailable."
                    } finally {Write-SetupLog "[PERF] Hardware monitor launch including consent took $($watch.ElapsedMilliseconds) ms."}
                }
                Set-Stage 91 'Starting the local web server and WebView2'
                $signal='Local\ECC-Preview-'+[guid]::NewGuid().ToString('N')
                $ready=[Threading.EventWaitHandle]::new($false,'ManualReset',$signal)
                $info=[Diagnostics.ProcessStartInfo]::new($runtime.DotNet,('"'+$assembly+'"'))
                $info.WorkingDirectory=$root
                $info.UseShellExecute=$false
                $info.CreateNoWindow=$true
                $info.RedirectStandardError=$true
                $info.EnvironmentVariables['ECC_PREVIEW_READY']=$signal
                $info.EnvironmentVariables.Remove('ECC_METRICS_KEY')
                if ($monitor) {$info.EnvironmentVariables['ECC_METRICS_KEY']=$monitor.Key}
                $child=[Diagnostics.Process]::Start($info)
                # Drain the pipe without retaining exception dumps or child output.
                $diagnostic=$child.StandardError.BaseStream.CopyToAsync([IO.Stream]::Null)
                Write-EccDesktopTranscript $capture spawn $child.Id
                $timer=[Diagnostics.Stopwatch]::StartNew()
                while (!$ready.WaitOne(120)) {
                    if ($child.HasExited) {
                        Write-SetupLog "[ERROR] Desktop process exited before signaling ready. Exit code $($child.ExitCode)."
                        throw 'Desktop initialization failed. See Logs\Startup\Preview.log for details.'
                    }
                    if ($timer.Elapsed.TotalSeconds -gt 90) {
                        # Only terminate this launcher's own unready, isolated preview.
                        $child.Kill()
                        $child.WaitForExit()
                        throw 'The preview did not start within 90 seconds. Close any other preview and retry.'
                    }
                }
                Write-SetupLog "[PERF] Start-Preview.ps1 | Desktop worker signaled readiness after $($timer.ElapsedMilliseconds) ms."
            }
            Set-Stage 100 'Desktop ready'
            break
        } catch {
            $failure=$_.Exception.Message
            Write-SetupLog "[ERROR] Startup failed after $($startupClock.ElapsedMilliseconds) ms. Error category $($_.Exception.GetType().Name)."
            Write-EccDesktopTranscript $capture failed
            if ($env:ECC_UPDATE_TOKEN) { exit 1 }
            if ($Smoke -or !$splash -or ($child -and !$child.HasExited)) { throw }
            if (!$splash.Retry($failure)) { Write-SetupLog '[CONTEXT] Start-Preview.ps1 | Operator exited after startup failure.'; exit 1 }
            Write-SetupLog '[CONTEXT] Start-Preview.ps1 | Operator requested a fresh startup check.'
            Write-EccDesktopTranscript $capture retry
            if ($child) { $child.Dispose(); $child=$null }
        } finally {
            if ($ready) { $ready.Dispose(); $ready=$null }
        }
    }
} finally {
    if ($splash) { $splash.Dispose() }
}
Write-SetupLog "[PERF] Desktop ready after $($startupClock.ElapsedMilliseconds) ms including prerequisites."
if ($child) {
    $lastMonitorState=''
    while (!$child.WaitForExit(5000)) {
        if($monitor){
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
    if ($exitCode) { Write-SetupLog "[ERROR] Desktop exited with code $exitCode. Review Logs\Desktop for context." }
    $child.Dispose()
    exit $exitCode
}
exit 0
} catch {
    Write-SetupLog "[ERROR] Start-Preview.ps1 | Startup chain stopped after $($startupClock.ElapsedMilliseconds) ms ($($_.Exception.GetType().Name))."
    throw
} finally {
    Write-SetupLog "[PERF] Start-Preview.ps1 | Elapsed since last startup attempt including session time was $($startupClock.ElapsedMilliseconds) ms."
    if ($monitor) {Stop-EccMonitor $monitor}
    if ($capture) {Stop-EccDesktopTranscript $capture}
    [AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',$null)
}
