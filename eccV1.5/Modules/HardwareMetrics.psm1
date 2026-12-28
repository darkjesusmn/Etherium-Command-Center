$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Host sensors. Sampling never downloads files or installs a driver.
# All queries run in the existing background metrics worker, never the UI thread.
$script:CpuComputer = $null
$script:CpuRetryAt = [datetime]::MinValue
$script:CpuLegacyReader = $null
$script:SensorThread = [Threading.Thread]::CurrentThread.ManagedThreadId
$script:SensorShared = $null
$script:SensorOwner = [guid]::NewGuid().ToString('N')
# One optional helper owner, on the same metrics worker as the CPU wrappers.
# A failed kill, exit check, stream drain or Dispose cannot authorize replacement.
# The slot retains private causes/tasks; only detached safe facts leave this module.
$script:GpuChild=$null
$script:GpuSequence=0L
$script:GpuNoticeSignature=''
$script:GpuNoticeAt=0L
$script:GpuCleanupEpisode=$false
# Exactly two module-owned slots, not a diagnostic registry of vendor objects.
# Failed Close retains the same slot and private cause. The metrics runspace
# stays alive until both closes return; a return is not physical-release proof.
$script:SensorPending = @{computer=$false;legacy=$false}
$script:SensorPendingKind = @{computer='none';legacy='none'}
$script:SensorErrors = @{computer=$null;legacy=$null}
$script:SensorEpisode = @{computer=0L;legacy=0L}
$script:SensorNoticeAt = @{computer=0L;legacy=0L}
$script:SensorFacts = @{acquiredReferences=0L;closeAttempts=0L;closeFailures=0L;closeReturned=0L;removedReferences=0L;failureEpisodes=0L;recoveries=0L;lastSlot='none';lastOrigin='none';lastOutcome='not_attempted';lastError='none';primaryError='none';startedAtUtc=$null;endedAtUtc=$null;closeMs=$null;episodeElapsedMs=$null}
$ExecutionContext.SessionState.Module.OnRemove = {
    # Normal worker shutdown already drained these slots. Forced module removal
    # can still fail: preserve private state and publish uncertainty, never claim
    # release or let optional diagnostics replace the removal caller's error.
    try { Close-EccHardwareSensors -Origin module_remove } catch { }
    if($null -ne $script:CpuComputer -or $null -ne $script:CpuLegacyReader){
        try { _PublishEccSensorOwnership 'removal_unconfirmed' } catch { }
    }
}

function Initialize-EccHardwareOwnership {
    param([hashtable]$SharedState)
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'Sensor ownership must be bound on its metrics worker thread.'}
    $script:SensorShared=$SharedState
    _PublishEccSensorOwnership 'observation'
}
function _EccSensorErrorKind($Failure) {
    if(-not $Failure){return 'none'}
    $errorObject=$Failure.Exception.GetBaseException()
    if($errorObject -is [OperationCanceledException]){return 'cancelled'}
    if($errorObject -is [UnauthorizedAccessException]){return 'access_denied'}
    if($errorObject -is [IO.IOException]){return 'io'}
    if($errorObject -is [InvalidOperationException]){return 'invalid_operation'}
    return 'other'
}
function _PublishEccSensorOwnership {
    param([string]$Transition)
    # Immutable scalar frame for background REC. No observer calls a native
    # getter or walks hardware/sensors; private errors never enter shared data.
    $at=[Diagnostics.Stopwatch]::GetTimestamp();$facts=$script:SensorFacts.Clone()
    $facts.ownerId=$script:SensorOwner;$facts.ownerManagedThreadId=$script:SensorThread
    $facts.callingManagedThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId
    $facts.computerReferences=[int]($null -ne $script:CpuComputer);$facts.legacyReferences=[int]($null -ne $script:CpuLegacyReader)
    $facts.computerCleanupPending=$script:SensorPending.computer;$facts.legacyCleanupPending=$script:SensorPending.legacy
    $facts.computerPendingError=$script:SensorPendingKind.computer
    $facts.legacyPendingError=$script:SensorPendingKind.legacy
    $facts.observedAtUtc=[DateTime]::UtcNow.ToString('o');$facts.observedAtTicks=$at
    $facts.captureMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency
    try{if($script:SensorShared){
        $script:SensorShared.SensorOwnershipHealth=$facts
        if($Transition -eq 'removal_unconfirmed'){$script:SensorShared.LastUnconfirmedSensorRemoval=$facts}
    }}catch{}
    if($Transition -eq 'observation'){return}
    # State/counters advance before best-effort publication. A failed/missing
    # human queue cannot repeat Close or suppress independently enabled REC.
    try{
        $state=$script:SensorShared
        if($state -and $null -ne $state.LogQueue){
            $description=switch($Transition){
                failed {'ECC could not close a CPU sensor wrapper. Its metrics worker retains the owner for retry; shutdown must wait.'}
                summary {'ECC is still retaining CPU sensor cleanup ownership after repeated close failures; the metrics worker will retry.'}
                removal_unconfirmed {'ECC removed the sensor module with CPU wrapper cleanup unconfirmed. Another retry is not guaranteed.'}
                recovered {'ECC retried CPU sensor cleanup and Close returned. ECC removed that wrapper reference; physical native release remains unverified.'}
            }
            $level=if($Transition -eq 'recovered'){'INFO'}else{'WARN'}
            $state.LogQueue.Enqueue(('['+$level+'][Sensors] '+$description))
            $settings=$state.Settings
            $debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
            if($debug){$state.LogQueue.Enqueue(('[DEBUG][Sensors] {0} Pending errors computer={14}, legacy={15}. Last {1} wrapper call on thread {2}, from {3}; outcome={4}, fixed error={5}, primary error={6}, attempts={7}, failed calls={8}, returned calls={9}. Close started UTC={10}, ended UTC={11}, execution={12:N3}ms; episode elapsed={13:N3}ms includes retry wait/other work. Queue wait and UI application are unmeasured.' -f $description,$facts.lastSlot,$facts.callingManagedThreadId,$facts.lastOrigin,$facts.lastOutcome,$facts.lastError,$facts.primaryError,$facts.closeAttempts,$facts.closeFailures,$facts.closeReturned,$facts.startedAtUtc,$facts.endedAtUtc,$facts.closeMs,$facts.episodeElapsedMs,$facts.computerPendingError,$facts.legacyPendingError))}
        }
    }catch{}
    try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::SensorOwnership($Transition,$facts)}}catch{}
}
function _CloseEccSensorSlot {
    param([ValidateSet('computer','legacy')][string]$Slot,[string]$Origin,$PrimaryFailure=$null)
    $owner=if($Slot -eq 'computer'){$script:CpuComputer}else{$script:CpuLegacyReader}
    if($null -eq $owner){return $true}
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'Sensor cleanup must run on its owning metrics worker thread.'}
    $started=[Diagnostics.Stopwatch]::GetTimestamp();$utc=[DateTime]::UtcNow;$wasPending=$script:SensorPending[$Slot];$failure=$null
    $script:SensorFacts.closeAttempts++
    try{$owner.Close()}catch{$failure=$_}
    $ended=[Diagnostics.Stopwatch]::GetTimestamp();$facts=$script:SensorFacts
    $facts.lastSlot=$Slot;$facts.lastOrigin=$Origin;$facts.startedAtUtc=$utc.ToString('o');$facts.endedAtUtc=[DateTime]::UtcNow.ToString('o')
    $facts.closeMs=($ended-$started)*1000.0/[Diagnostics.Stopwatch]::Frequency;$facts.primaryError=_EccSensorErrorKind $PrimaryFailure
    $transition='observation'
    if($failure){
        $facts.closeFailures++;$facts.lastOutcome='retained';$facts.lastError=_EccSensorErrorKind $failure
        $script:SensorPending[$Slot]=$true;$script:SensorErrors[$Slot]=$failure
        $script:SensorPendingKind[$Slot]=$facts.lastError
        if(-not $wasPending){$facts.failureEpisodes++;$script:SensorEpisode[$Slot]=$started;$transition='failed'}
        elseif(($ended-$script:SensorNoticeAt[$Slot])*1000.0/[Diagnostics.Stopwatch]::Frequency -ge 30000){$transition='summary'}
    }else{
        $facts.closeReturned++;$facts.lastOutcome='close_returned';$facts.lastError='none'
        # The creator-thread check prevents replacement during this call. Clear
        # only after Close returns; failed/partially closed objects stay owned.
        if($Slot -eq 'computer'){$script:CpuComputer=$null}else{$script:CpuLegacyReader=$null}
        $facts.removedReferences++;$script:SensorPending[$Slot]=$false;$script:SensorErrors[$Slot]=$null
        $script:SensorPendingKind[$Slot]='none'
        if($wasPending){$facts.recoveries++;$transition='recovered'}
    }
    $facts.episodeElapsedMs=if($script:SensorEpisode[$Slot]){($ended-$script:SensorEpisode[$Slot])*1000.0/[Diagnostics.Stopwatch]::Frequency}else{$facts.closeMs}
    if($transition -ne 'observation'){$script:SensorNoticeAt[$Slot]=$ended}
    if(-not $failure){$script:SensorEpisode[$Slot]=0L}
    if($failure -and $Origin -eq 'module_remove'){$transition='observation'}
    _PublishEccSensorOwnership $transition
    return ($null -eq $failure)
}
function _RecordEccSensorAcquired {
    param([ValidateSet('computer','legacy')][string]$Slot='computer')
    # Constructor failure/absence is not acquisition. Check the assigned slot,
    # even when the other native wrapper is legitimately still retained.
    $owner=if($Slot -eq 'computer'){$script:CpuComputer}else{$script:CpuLegacyReader}
    if($null -eq $owner){return}
    $script:SensorFacts.acquiredReferences++
    # A later owner generation must not inherit an earlier terminal cleanup.
    if($script:SensorShared -and $script:SensorShared.MetricsProviderCleanupHealth.returned){$script:SensorShared.MetricsProviderCleanupHealth=$null}
    _PublishEccSensorOwnership 'observation'
}

function ConvertFrom-EccFx8350TemperatureRegister {
    param([uint32]$Register)
    # FX-8350 (family 15h, model 02h): D18F3xA4 CurTmp[31:21], 1/8 C.
    # The bundled Amd10Cpu.Update uses the normal conversion for range
    # selectors 0, 1 and 2. Never assume the special range (3) is normal.
    if ($Register -eq 0 -or $Register -eq [uint32]::MaxValue -or ($Register -band 0x30000) -eq 0x30000) { return $null }
    $temperature = (($Register -shr 21) -band 0x7FF) / 8.0
    if ($temperature -gt 0 -and $temperature -lt 150) { return $temperature }
    return $null
}

function Get-EccFx8350Temperature {
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'CPU sensor reads must run on their owning metrics worker thread.'}
    $name = [string](Get-ItemProperty -LiteralPath 'HKLM:\HARDWARE\DESCRIPTION\System\CentralProcessor\0' -Name ProcessorNameString -ErrorAction Stop).ProcessorNameString
    $script:FxReadIssue=$null
    if ($name.Trim() -notmatch '^AMD\s+FX(?:\(tm\)|\u2122)?[-\s]*8350\b') { return $null }
    # The bundled library detects this CPU's CPUID but can omit its hardware
    # object. Use its same signed PawnIO legacy-AMD reader directly for this model.
    # The short-lived legacy reader still has a bounded owner slot. A thrown
    # Close must not lose it or replace the original register-read exception.
    if($script:CpuLegacyReader -and -not (_CloseEccSensorSlot legacy retry)){throw $script:SensorErrors.legacy}
    $primaryFailure=$null;$temperature=$null
    try {
        $script:CpuLegacyReader = New-Object LibreHardwareMonitor.PawnIo.AmdFamily10
        _RecordEccSensorAcquired legacy
        $register=$script:CpuLegacyReader.ReadMiscCtl(0, [uint32]0xA4)
        $temperature=ConvertFrom-EccFx8350TemperatureRegister -Register $register
        if($null -eq $temperature){
            $script:FxReadIssue=if($register -eq 0 -or $register -eq [uint32]::MaxValue){'PawnIO returned an empty or invalid CPU register.'}
                elseif(($register -band 0x30000) -eq 0x30000){'The CPU returned an unsupported temperature range.'}
                else{'The CPU returned an out-of-range temperature.'}
        }
    } catch {$primaryFailure=$_}
    $closed=_CloseEccSensorSlot legacy legacy_sample $primaryFailure
    if($primaryFailure){throw $primaryFailure}
    if(-not $closed){throw $script:SensorErrors.legacy}
    return $temperature
}

function Disable-EccNativeSensorHistory {
    param([object[]]$Sensors)
    # ECC owns the plotted history. The bundled reader is used for current
    # values only, so do not retain a second day-long series per CPU sensor.
    foreach ($sensor in $Sensors) {
        if ($null -ne $sensor) { $sensor.ValuesTimeWindow = [TimeSpan]::Zero }
    }
}

function Get-EccNativeCpuTemperature {
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'CPU sensor reads must run on their owning metrics worker thread.'}
    $status = [ordered]@{ Temperature = $null; Status = 'Unavailable'; Detail = ''; Source = 'ECC built-in LibreHardwareMonitor 0.9.6' }
    # A failed Close may have partially closed a native object. Retry release
    # before any registry/library/probe work; never sample/reopen/replace it.
    foreach($slot in @('computer','legacy')){if($script:SensorPending[$slot]){if(-not (_CloseEccSensorSlot $slot retry)){$status.Status='CleanupPending';$status.Detail='CPU sensor cleanup remains pending; ECC retains the wrapper for retry.';return [pscustomobject]$status}}}
    try {
        # Check the registry before loading the library: PawnIO's own detection is
        # cached for the process lifetime, so a missing-driver result must not be cached.
        $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64)
        $key = $null; $version = $null
        try {
            $key = $registry.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PawnIO')
            if ($key) { $null = [version]::TryParse([string]$key.GetValue('DisplayVersion'), [ref]$version) }
        } finally { if ($key) { $key.Dispose() }; $registry.Dispose() }
        if (-not $version -or $version -lt [version]'2.0') {
            $status.Status = 'NeedsDriver'
            $status.Detail = 'Double-click CPU to install the bundled signed PawnIO sensor driver. This is a one-time setup on this PC.'
            return [pscustomobject]$status
        }
        $library = Join-Path $PSScriptRoot 'HardwareSensors\LibreHardwareMonitorLib.dll'
        $null = [Reflection.Assembly]::LoadFrom($library)
        $legacyTemperature = Get-EccFx8350Temperature
        if ($null -ne $legacyTemperature) {
            $status.Temperature = $legacyTemperature
            $status.Status = 'Ready'
            $status.Source = 'AMD FX-8350 CPU control temperature (PawnIO)'
            $status.Detail = 'CPU control temperature read directly through the bundled legacy-AMD sensor reader.'
            return [pscustomobject]$status
        }
        if (-not $script:CpuComputer) {
            if ([datetime]::UtcNow -lt $script:CpuRetryAt) { $status.Detail = 'CPU sensor reader will retry shortly.'; return [pscustomobject]$status }
            $script:CpuRetryAt = [datetime]::UtcNow.AddSeconds(30)
            $script:CpuComputer = New-Object LibreHardwareMonitor.Hardware.Computer
            _RecordEccSensorAcquired
            $script:CpuComputer.IsCpuEnabled = $true
            if ($script:FxReadIssue -and $script:CpuComputer.PSObject.Properties['IsMotherboardEnabled']) {
                $script:CpuComputer.IsMotherboardEnabled = $true
            }
            $script:CpuComputer.Open()
        }
        $sensors = @(
            foreach ($hardware in $script:CpuComputer.Hardware) {
                if ([string]$hardware.HardwareType -eq 'Cpu') {
                    Disable-EccNativeSensorHistory -Sensors $hardware.Sensors
                    $hardware.Update()
                    # Update may activate additional sensors on this hardware.
                    Disable-EccNativeSensorHistory -Sensors $hardware.Sensors
                    $hardware.Sensors | Where-Object {
                        [string]$_.SensorType -eq 'Temperature' -and $null -ne $_.Value -and
                        $_.Value -gt 0 -and $_.Value -lt 150 -and $_.Name -notmatch 'Distance|TjMax'
                    }
                }
            }
        )
        $package = @($sensors | Where-Object Name -match 'Package|Tctl|Tdie')
        if (!$sensors.Count -and $script:FxReadIssue) {
            $socket = Get-EccCpuSocketTemperature $script:CpuComputer
            if ($null -ne $socket) {
                $status.Temperature = $socket
                $status.Status = 'Ready'
                $status.Source = 'Motherboard CPU socket (LibreHardwareMonitor)'
                $status.Detail = 'AMD FX-8350: '+$script:FxReadIssue+' Displaying the board CPU socket reading, not a core temperature.'
                return [pscustomobject]$status
            }
        }
        if ($package.Count) { $sensors = $package }
        if ($sensors.Count) {
            $status.Temperature = [double]($sensors | Measure-Object Value -Maximum).Maximum
            $status.Status = 'Ready'
            $status.Detail = 'ECC built-in sensor reader (hottest CPU package/core).'
        } else {
            $cpuDevices = @($script:CpuComputer.Hardware | Where-Object { [string]$_.HardwareType -eq 'Cpu' })
            if ($script:FxReadIssue) {
                $status.Status = 'FxSensorUnavailable'
                $status.Detail = 'AMD FX-8350: '+$script:FxReadIssue+' Run Check CPU Sensors.bat on the server to inspect driver access and CPU readings.'
            } elseif ($cpuDevices.Count -eq 0) {
                $status.Status = 'CpuNotDetected'
                $status.Detail = 'The sensor library did not discover a CPU device, although PawnIO is installed. Run Check CPU Sensors.bat in the ECC folder to save the CPU-detection report; reinstalling the driver is not indicated by this result.'
            } else {
                $status.Detail = 'CPU devices were found, but no valid temperature value was returned. Run Check CPU Sensors.bat in the ECC folder for sensor and driver details.'
            }
            # Recover if device discovery or driver availability changes after opening.
            if ([datetime]::UtcNow -ge $script:CpuRetryAt) {
                if(-not (_CloseEccSensorSlot computer no_readings)){$status.Status='CleanupPending';$status.Detail='CPU sensor cleanup remains pending; ECC retains the wrapper for retry.'}
            }
        }
    } catch {
        $status.Detail = 'CPU sensor reader failed: ' + $_.Exception.Message
        # Keep the sampling cause in the original status even if cleanup fails.
        # Independent cleanup facts contain only safe fixed categories.
        [void](_CloseEccSensorSlot computer sample_failure $_)
    }
    [pscustomobject]$status
}

function Close-EccHardwareSensors {
    param([ValidateSet('shutdown','module_remove')][string]$Origin='shutdown')
    # Attempt both independent slots before throwing the first private cause.
    # Successful slots are not retried; failed slots remain reachable for retry.
    $computerReturned=_CloseEccSensorSlot computer $Origin
    $legacyReturned=_CloseEccSensorSlot legacy $Origin
    # Independent cleanup: a CPU failure must not starve the helper, or vice versa.
    $gpuReturned=$true
    if($script:GpuChild){$gpuFrame=_NewEccGpuFrame $Origin;$gpuReturned=_CloseEccGpuChild $gpuFrame;$gpuFrame.outcome=if($gpuReturned){'cleanup_returned'}else{'cleanup_pending'};_PublishEccGpuFrame $gpuFrame}
    if(-not $computerReturned){throw $script:SensorErrors.computer}
    if(-not $legacyReturned){throw $script:SensorErrors.legacy}
    if(-not $gpuReturned){throw 'Optional GPU helper cleanup is still pending on its owning metrics worker.'}
}
function Complete-EccHardwareSensors {
    try{Close-EccHardwareSensors;return $true}catch{return $false}
}
function ConvertTo-EccSensorNumber {
    param($Value)
    $number = 0.0
    if ([double]::TryParse([string]$Value, [Globalization.NumberStyles]::Float,
        [Globalization.CultureInfo]::InvariantCulture, [ref]$number) -and
        -not [double]::IsNaN($number) -and -not [double]::IsInfinity($number) -and $number -ge 0) {
        return $number
    }
    return $null
}

function _NewEccGpuFrame([string]$Origin='sample') {
    $script:GpuSequence++
    $id=[guid]::NewGuid().ToString('N')
    return @{ownerId=$script:SensorOwner;callId=$id;probeId=$(if($script:GpuChild){$script:GpuChild.ProbeId}else{$id});sequence=$script:GpuSequence;origin=$Origin;
        outcome='failed';primaryOutcome=$(if($script:GpuChild){$script:GpuChild.PrimaryOutcome}else{'none'});stage='discovery';error='none';cleanupError='none';
        ownerAcquired=$false;startRequested=$false;startReturned=$false;exitConfirmed=$false;killAttempted=$false;killReturned=$false;disposeReturned=$false;retained=$false;streamsComplete=$true;
        helperApplied=$false;validFields=0;priorFields=0;resultFields=0;callingManagedThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId;
        startedAtTicks=[Diagnostics.Stopwatch]::GetTimestamp();endedAtTicks=0L;startedAtUtc=[DateTime]::UtcNow.ToString('o');endedAtUtc=$null;
        discoveryMs=$null;launchMs=$null;waitMs=$null;outputMs=$null;parseMs=$null;cleanupMs=$null;otherMs=0.0;elapsedMs=0.0}
}
function _CloseEccGpuChild([hashtable]$Frame) {
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'GPU helper cleanup must run on its owning metrics worker thread.'}
    $slot=$script:GpuChild;if(-not $slot){return $true}
    $Frame.ownerAcquired=$true
    $at=[Diagnostics.Stopwatch]::GetTimestamp();$cause=$null
    try {
        if(-not $slot.ExitConfirmed){
            # Invoke the CLR getter explicitly: PowerShell's property adapter can
            # turn a throwing getter into a null value. Unknown must not become
            # permission to Kill, nor a false child-exit/release confirmation.
            if($slot.MayHaveStarted -and $slot.Process.get_HasExited()){$slot.ExitConfirmed=$true}
            elseif($slot.MayHaveStarted) {
                # Kill is a request, not an exit receipt. Target only this owned
                # wrapper, then bound confirmation; never search by process name.
                $Frame.killAttempted=$true;$slot.Process.Kill();$Frame.killReturned=$true
                $slot.ExitConfirmed=[bool]$slot.Process.WaitForExit(100)
                if(-not $slot.ExitConfirmed){$slot.ExitConfirmed=[bool]$slot.Process.get_HasExited()}
            }
        }
        if(($slot.ExitConfirmed -or -not $slot.MayHaveStarted) -and -not $slot.DisposeReturned){$slot.Process.Dispose();$slot.DisposeReturned=$true}
    }catch{$cause=$_;$slot.CleanupFailure=$_;$Frame.cleanupError=_EccSensorErrorKind $_}
    # An exited child and returned Dispose still do not finish an outstanding
    # redirected read. Keep the two task references bounded in the same slot.
    $complete=$true
    foreach($task in @($slot.Stdout,$slot.Stderr)){
        if($null -ne $task){if(-not $task.IsCompleted){$complete=$false}elseif($task.IsFaulted){$null=$task.Exception}}
    }
    $Frame.exitConfirmed=$slot.ExitConfirmed;$Frame.disposeReturned=$slot.DisposeReturned;$Frame.streamsComplete=$complete
    $returned=($slot.ExitConfirmed -or -not $slot.MayHaveStarted) -and $slot.DisposeReturned -and $complete
    $Frame.retained=(-not $returned);$Frame.primaryOutcome=$slot.PrimaryOutcome
    if($returned){$script:GpuChild=$null}
    $Frame.cleanupMs=([Diagnostics.Stopwatch]::GetTimestamp()-$at)*1000.0/[Diagnostics.Stopwatch]::Frequency
    return [bool]$returned
}
function _PublishEccGpuFrame([hashtable]$Frame) {
    $Frame.endedAtTicks=[Diagnostics.Stopwatch]::GetTimestamp();$Frame.endedAtUtc=[DateTime]::UtcNow.ToString('o')
    $Frame.elapsedMs=($Frame.endedAtTicks-$Frame.startedAtTicks)*1000.0/[Diagnostics.Stopwatch]::Frequency
    $measured=0.0;foreach($key in @('discoveryMs','launchMs','waitMs','outputMs','parseMs','cleanupMs')){if($null -ne $Frame[$key]){$measured+=$Frame[$key]}}
    $Frame.otherMs=[Math]::Max(0.0,[double]($Frame.elapsedMs-$measured))
    # Publish fresh scalar facts even when the bounded sinks stay quiet. This is
    # an invocation receipt, not a measurement-age or physical resource proof.
    try{if($script:SensorShared){$script:SensorShared.GpuProbeHealth=$Frame.Clone()}}catch{}
    $signature=@($Frame.origin,$Frame.outcome,$Frame.primaryOutcome,$Frame.stage,$Frame.error,$Frame.cleanupError,$Frame.retained,$Frame.exitConfirmed,$Frame.disposeReturned,$Frame.streamsComplete,$Frame.helperApplied,$Frame.validFields,$Frame.priorFields,$Frame.resultFields)-join '|'
    $transition=if($signature -ne $script:GpuNoticeSignature){'changed'}elseif(($Frame.endedAtTicks-$script:GpuNoticeAt)*1000.0/[Diagnostics.Stopwatch]::Frequency -ge 30000){'summary'}else{''}
    $cleanupTransition=if($Frame.retained -and -not $script:GpuCleanupEpisode){'failed'}elseif(-not $Frame.retained -and $script:GpuCleanupEpisode){'recovered'}else{''}
    $script:GpuCleanupEpisode=$Frame.retained
    if(-not $transition -and -not $cleanupTransition){return}
    $script:GpuNoticeSignature=$signature;$script:GpuNoticeAt=$Frame.endedAtTicks
    # Optional absence/unsupported readings are not normal warnings. Only an
    # actual retained cleanup owner starts an operator failure/recovery episode.
    try{
        $state=$script:SensorShared
        if($state -and $null -ne $state.LogQueue){
            if($cleanupTransition -eq 'failed'){$state.LogQueue.Enqueue('[WARN][GPU] ECC could not confirm optional GPU helper cleanup. Its metrics worker retains the owner for retry; shutdown must wait.')}
            elseif($cleanupTransition -eq 'recovered'){$state.LogQueue.Enqueue('[INFO][GPU] ECC finished retained GPU helper cleanup: a possibly started child has confirmed exit, or Start returned false; wrapper Dispose returned and redirected reads finished. The metrics worker removed that owner reference; physical native release remains unverified.')}
            $settings=$state.Settings;$debug=$settings -and $(if($settings.ContainsKey('DebugMode')){$settings.DebugMode -eq $true}else{$settings.EnableDebugLogging -eq $true})
            if($debug){
                $explanation=switch($Frame.outcome){
                    absent {'The optional NVIDIA helper is absent; ECC keeps the other provider readings.'}
                    valid {'The helper returned four usable GPU fields; ECC selected that helper row.'}
                    partial {'The helper returned some usable GPU fields; missing fields stay unavailable in the selected row.'}
                    unsupported {'The helper row contains no usable GPU fields; ECC preserves unavailable values in that selected row.'}
                    malformed {'The helper returned no parseable row; ECC keeps the other provider readings.'}
                    nonzero {'The helper exited unsuccessfully; ECC keeps the other provider readings.'}
                    timeout {'The helper exceeded the execution wait; ECC attempted cleanup and keeps the other provider readings.'}
                    cleanup_pending {'A prior helper owner still needs cleanup; ECC retries that owner and defers a replacement probe.'}
                    cleanup_returned {'Cleanup finished for the prior helper owner; a later sample may start a replacement probe.'}
                    not_started {'The helper did not report a successful start; ECC keeps the other provider readings.'}
                    cancelled {'The optional helper operation was cancelled; ECC keeps the readings already prepared.'}
                    default {'The optional helper failed; ECC keeps the readings already prepared and reports cleanup separately.'}
                }
                $phase=@('discoveryMs','launchMs','waitMs','outputMs','parseMs','cleanupMs','otherMs'|ForEach-Object {if($null -eq $Frame[$_]){$_+'=not measured'}else{$_+'='+([double]$Frame[$_]).ToString('N3',[Globalization.CultureInfo]::InvariantCulture)}})-join ', '
                $state.LogQueue.Enqueue(('[DEBUG][GPU] ECC checked optional GPU telemetry on metrics worker thread {0}. {1} Origin={2}; outcome={3}; primary outcome={4}; stage={5}; fixed errors={6}/{7}. Start requested/returned={8}/{9}; exit confirmed={10}; kill requested/returned={11}/{12}; wrapper Dispose returned={13}; reads finished={14}; owner retained={15}. Usable helper fields={16}; prior/result provider fields={17}/{18}. Call={19}; probe={20}; UTC {21} to {22}; elapsed={23:N3}ms; {24}. Timings are this invocation only; worker queue wait, measurement age, UI application and layout are not measured.' -f $Frame.callingManagedThreadId,$explanation,$Frame.origin,$Frame.outcome,$Frame.primaryOutcome,$Frame.stage,$Frame.error,$Frame.cleanupError,$Frame.startRequested,$Frame.startReturned,$Frame.exitConfirmed,$Frame.killAttempted,$Frame.killReturned,$Frame.disposeReturned,$Frame.streamsComplete,$Frame.retained,$Frame.validFields,$Frame.priorFields,$Frame.resultFields,$Frame.callId,$Frame.probeId,$Frame.startedAtUtc,$Frame.endedAtUtc,$Frame.elapsedMs,$phase))
            }
        }
    }catch{}
    try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::GpuProbe($transition,$Frame)}}catch{}
}
function _InvokeEccGpuProbe($Result) {
    if([Threading.Thread]::CurrentThread.ManagedThreadId -ne $script:SensorThread){throw 'GPU helper probes must run on their owning metrics worker thread.'}
    $frame=_NewEccGpuFrame
    $frame.priorFields=@('GpuUsage','GpuTemperature','VramUsedGB','VramTotalGB'|Where-Object {$null -ne $Result[$_]}).Count
    if($script:GpuChild){
        $returned=_CloseEccGpuChild $frame;$frame.stage='cleanup';$frame.outcome=if($returned){'cleanup_returned'}else{'cleanup_pending'}
    }else{
        $phase=$null;$phaseAt=0L
        try{
            $phase='discovery';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp()
            $smi=Get-Command nvidia-smi.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
            $frame.discoveryMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;$phase=$null
            if(-not $smi){$frame.outcome='absent'}else{
                $frame.stage='construction';$process=New-Object System.Diagnostics.Process
                $script:GpuChild=@{Process=$process;ProbeId=$frame.probeId;MayHaveStarted=$false;ExitConfirmed=$false;DisposeReturned=$false;Stdout=$null;Stderr=$null;PrimaryFailure=$null;CleanupFailure=$null;PrimaryOutcome='failed'}
                if($script:SensorShared -and $script:SensorShared.MetricsProviderCleanupHealth.returned){$script:SensorShared.MetricsProviderCleanupHealth=$null}
                $process.StartInfo.FileName=$smi.Source
                $fields='name,utilization.gpu,temperature.gpu,memory.used,memory.total'
                if($Result.Contains('GpuClockMhz')){$fields+=',clocks.current.graphics,clocks.current.memory'}
                $process.StartInfo.Arguments="--id=0 --query-gpu=$fields --format=csv,noheader,nounits"
                $process.StartInfo.UseShellExecute=$false;$process.StartInfo.CreateNoWindow=$true;$process.StartInfo.RedirectStandardOutput=$true;$process.StartInfo.RedirectStandardError=$true
                $phase='launch';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp()
                $frame.startRequested=$true;$script:GpuChild.MayHaveStarted=$true;$frame.startReturned=[bool]$process.Start()
                $frame.launchMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;$phase=$null
                if(-not $frame.startReturned){$script:GpuChild.MayHaveStarted=$false;$frame.outcome='not_started'}else{
                    $phase='output';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp()
                    $script:GpuChild.Stdout=$process.StandardOutput.ReadToEndAsync();$script:GpuChild.Stderr=$process.StandardError.ReadToEndAsync()
                    $frame.outputMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;$phase=$null
                    $phase='wait';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp();$exited=$process.WaitForExit(1200)
                    $frame.waitMs=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;$phase=$null
                    if(-not $exited){$frame.outcome='timeout'}else{
                        $script:GpuChild.ExitConfirmed=$true
                        if($process.get_ExitCode() -ne 0){$frame.outcome='nonzero'}else{
                            # Child exit does not guarantee inherited output handles
                            # closed. Never block on Result until both waits finish.
                            $phase='output';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp()
                            $ready=$script:GpuChild.Stdout.Wait(100) -and $script:GpuChild.Stderr.Wait(100)
                            if(-not $ready){$frame.outcome='timeout'}else{
                                $text=$script:GpuChild.Stdout.Result
                                $frame.outputMs+=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;$phase=$null
                                $phase='parse';$frame.stage=$phase;$phaseAt=[Diagnostics.Stopwatch]::GetTimestamp()
                                $row=$text | ConvertFrom-Csv -Header Name,Usage,Temperature,Used,Total,CoreClock,MemoryClock | Select-Object -First 1
                                if($row){
                                    $Result.GpuName=$row.Name.Trim();$Result.GpuUsage=ConvertTo-EccSensorNumber $row.Usage;$Result.GpuTemperature=ConvertTo-EccSensorNumber $row.Temperature
                                    $used=ConvertTo-EccSensorNumber $row.Used;$total=ConvertTo-EccSensorNumber $row.Total
                                    $Result.VramUsedGB=if($null -ne $used){$used/1024}else{$null};$Result.VramTotalGB=if($null -ne $total -and $total -gt 0){$total/1024}else{$null}
                                    if($Result.Contains('GpuClockMhz')){
                                        # Replace both values, including N/A, when NVIDIA takes over the adapter.
                                        $Result.GpuClockMhz=ConvertTo-EccSensorNumber $row.CoreClock
                                        $Result.VramClockMhz=ConvertTo-EccSensorNumber $row.MemoryClock
                                    }
                                    $Result.Source='NVIDIA driver (GPU 0)';$frame.helperApplied=$true
                                    $frame.validFields=@('GpuUsage','GpuTemperature','VramUsedGB','VramTotalGB'|Where-Object {$null -ne $Result[$_]}).Count
                                    $frame.outcome=if($frame.validFields -eq 4){'valid'}elseif($frame.validFields){'partial'}else{'unsupported'}
                                }else{$frame.outcome='malformed'}
                            }
                        }
                    }
                }
            }
        }catch{
            $frame.error=_EccSensorErrorKind $_;$frame.outcome=if($frame.error -eq 'cancelled'){'cancelled'}elseif($frame.stage -eq 'parse'){'malformed'}else{'failed'}
            if($script:GpuChild){$script:GpuChild.PrimaryFailure=$_}
        }finally{
            if($phase){$key=$phase+'Ms';$elapsed=([Diagnostics.Stopwatch]::GetTimestamp()-$phaseAt)*1000.0/[Diagnostics.Stopwatch]::Frequency;if($null -eq $frame[$key]){$frame[$key]=$elapsed}else{$frame[$key]+=$elapsed}}
            if($script:GpuChild){$script:GpuChild.PrimaryOutcome=$frame.outcome;[void](_CloseEccGpuChild $frame)}
            $frame.primaryOutcome=$frame.outcome
        }
    }
    $frame.resultFields=@('GpuUsage','GpuTemperature','VramUsedGB','VramTotalGB'|Where-Object {$null -ne $Result[$_]}).Count
    _PublishEccGpuFrame $frame
    return $frame.Clone()
}

function Get-EccCpuSocketTemperature($computer) {
    foreach ($board in $computer.Hardware) {
        if ([string]$board.HardwareType -ne 'Motherboard') { continue }
        foreach ($chip in $board.SubHardware) {
            if ([string]$chip.HardwareType -ne 'SuperIO') { continue }
            Disable-EccNativeSensorHistory -Sensors $chip.Sensors
            $chip.Update()
            Disable-EccNativeSensorHistory -Sensors $chip.Sensors
            foreach ($sensor in $chip.Sensors) {
                if ([string]$sensor.SensorType -eq 'Temperature' -and $sensor.Name -match '^CPU(?: Socket| \(Socket\))?$' -and
                    $sensor.Value -gt 0 -and $sensor.Value -lt 150) { return [double]$sensor.Value }
            }
        }
    }
}

function Set-EccRamLabels($Labels,$Modules) {
    if(!$Modules.Count){return}
    # SMBIOS Type 17. Win32_PhysicalMemory exposes no DRAM timing tuple.
    $types=@{20='DDR';21='DDR2';22='DDR2 FB-DIMM';24='DDR3';26='DDR4';27='LPDDR';
        28='LPDDR2';29='LPDDR3';30='LPDDR4';34='DDR5';35='LPDDR5';38='LPDDR6'}
    $known=@(foreach($dimm in $Modules){
        $code=[int]$dimm.SMBIOSMemoryType
        if($code -in 0,1,2){$code=[int]$dimm.MemoryType}
        if($types.ContainsKey($code)){$types[$code]}
    })
    $unique=@($known | Sort-Object -Unique)
    if($unique.Count -gt 1){$Labels.RamType='Mixed'}
    elseif($known.Count -eq $Modules.Count){$Labels.RamType=$unique[0]}

    # Never combine configured and rated speeds or mask conflicting values.
    foreach($field in 'ConfiguredClockSpeed','Speed'){
        $rates=@(foreach($dimm in $Modules){
            $rate=[long]$dimm.$field
            if($rate -gt 0 -and $rate -lt 65535){[int]$rate}
        })
        if(@($rates | Sort-Object -Unique).Count -gt 1){$Labels.RamSpeedSource='Mixed';return}
        if($rates.Count -eq $Modules.Count){
            $Labels.RamSpeedMts=$rates[0]
            $Labels.RamSpeedSource=if($field -eq 'Speed'){'Rated'}else{'Configured'}
            return
        }
    }
}

function Get-EccHardwareLabels {
    # Desktop sensor worker only. Never send storage IDs or serial numbers to the host.
    $now=[Diagnostics.Stopwatch]::GetTimestamp()
    if($script:HardwareLabels -and $now -lt $script:LabelsExpire){return $script:HardwareLabels}
    $labels=@{CpuName=$null;RamType=$null;RamSpeedMts=$null;RamSpeedSource=$null;RamTimings=$null;Drives=@{};FailedQueries=0}
    $query=@{OperationTimeoutSec=1;ErrorAction='Stop'}
    try{
        $names=@(Get-CimInstance Win32_Processor -Property Name @query |
            ForEach-Object {([string]$_.Name).Trim() -replace '\s+',' '} | Where-Object {$_} | Sort-Object -Unique)
        if($names.Count){$labels.CpuName=$names -join ' / '}
    }catch{$labels.FailedQueries++}
    # Restricted desktop accounts can read the local CPU brand even when CIM
    # is denied. Keep the failed query visible in the worker's health report.
    if(!$labels.CpuName){
        try{
            $brand=(Get-ItemProperty -LiteralPath 'HKLM:\HARDWARE\DESCRIPTION\System\CentralProcessor\0' -Name ProcessorNameString -ErrorAction Stop).ProcessorNameString
            if($brand -and $brand.Trim()){$labels.CpuName=$brand.Trim() -replace '\s+',' '}
        }catch{$labels.FailedQueries++}
    }
    try{
        $dimms=@(Get-CimInstance Win32_PhysicalMemory -Property ConfiguredClockSpeed,Speed,SMBIOSMemoryType,MemoryType @query)
        Set-EccRamLabels $labels $dimms
    }catch{$labels.FailedQueries++}
    $query.Namespace='root\Microsoft\Windows\Storage'
    $media=@{3='HDD';4='SSD';5='SCM'}
    $bus=@{1='SCSI';2='ATAPI';3='ATA';4='IEEE 1394';6='Fibre Channel';7='USB';8='RAID';9='iSCSI';
        10='SAS';11='SATA';12='SD';13='MMC';14='Virtual';15='File backed';16='Storage Spaces';17='NVMe';18='SCM';19='UFS'}
    $physical=@()
    try{
        $physical=@(Get-CimInstance MSFT_PhysicalDisk -Property UniqueId,MediaType @query)
    }catch{$labels.FailedQueries++}
    try{
        $disks=@(Get-CimInstance MSFT_Disk -Property Number,UniqueId,BusType @query)
        $partitions=@(Get-CimInstance MSFT_Partition -Property DriveLetter,DiskNumber @query)
        foreach($part in $partitions){
            $letter=([string]$part.DriveLetter).ToUpperInvariant()
            if($letter -notmatch '^[A-Z]$'){continue}
            $key=$letter+':'
            # Count even unresolved partitions. One resolvable member does
            # not identify a whole spanned volume.
            if($labels.Drives.ContainsKey($key)){$labels.Drives[$key]=$null;continue}
            $labels.Drives[$key]=$null
            if($null -eq $part.DiskNumber){continue}
            $disk=@($disks | Where-Object {$null -ne $_.Number -and $_.Number -eq $part.DiskNumber})
            if($disk.Count -ne 1){continue}
            $id=([string]$disk[0].UniqueId).Trim()
            $matchesById=@($physical | Where-Object {$id -and ([string]$_.UniqueId).Trim() -eq $id})
            $type=if($matchesById.Count -eq 1){$media[[int]$matchesById[0].MediaType]}
            $labels.Drives[$key]=@{MediaType=$type;BusType=$bus[[int]$disk[0].BusType]}
        }
    }catch{$labels.FailedQueries++}
    $script:LabelsExpire=$now+60*[Diagnostics.Stopwatch]::Frequency
    $script:HardwareLabels=$labels
    return $labels
}

function Get-EccRamTimings($Sensors) {
    $values=@{}
    $parent=$null
    foreach($sensor in $Sensors){
        if($sensor.Parent -notmatch '/(?:ram|memory|dram|dimm)/' -or
           $sensor.SensorType -notin 'Factor','Timing','Cycles' -or
           $sensor.Name -notmatch '^(t?CL|tRCD|tRP|tRAS)(?: \(cycles\))?$'){continue}
        $key=$Matches[1] -replace '^CL$','tCL'
        if($parent -and $parent -ne $sensor.Parent){return}
        $parent=$sensor.Parent
        $value=$sensor.Value -as [double]
        if(!($value -gt 0 -and $value -lt 65535 -and [math]::Truncate($value) -eq $value)){return}
        if($values.ContainsKey($key) -and $values[$key] -ne $value){return}
        $values[$key]=[int]$value
    }
    if($values.Count -eq 4){return $values['tCL','tRCD','tRP','tRAS'] -join '-'}
}

function Get-EccHardwareSnapshot {
    param($MonitorCpu,[switch]$IncludeLabels)
    $result = [ordered]@{ SampledAt = [datetime]::UtcNow; CpuTemperature = $null;
        GpuUsage = $null; GpuTemperature = $null; VramUsedGB = $null; VramTotalGB = $null;
        GpuName = ''; Source = 'Unavailable'; CpuSource = 'Unavailable'; CpuStatus = 'Unavailable'; CpuDetail = '' }
    if($IncludeLabels){
        # Timings belong to this sample only. Leave cached CIM labels untouched.
        $result.Labels=(Get-EccHardwareLabels).Clone()
        $result.GpuClockMhz=$null
        $result.VramClockMhz=$null
    }

    # These providers expose actual CPU sensors; ACPI thermal zones are not CPU temperature.
    foreach ($provider in @('LibreHardwareMonitor', 'OpenHardwareMonitor')) {
        try {
            $sensors = @(Get-CimInstance -Namespace "root\$provider" -ClassName Sensor -OperationTimeoutSec 1 -ErrorAction Stop)
            if($IncludeLabels -and !$result.Labels.RamTimings){$result.Labels.RamTimings=Get-EccRamTimings $sensors}
            $cpuTemps = @($sensors | Where-Object { $_.SensorType -eq 'Temperature' -and $_.Parent -match '/(?:intelcpu|amdcpu)/' -and $null -ne $_.Value -and $_.Value -gt 0 -and $_.Value -lt 150 -and $_.Name -notmatch 'Distance|TjMax' })
            $package = @($cpuTemps | Where-Object { $_.Name -match 'Package|Tctl|Tdie' })
            if ($package.Count -gt 0) { $cpuTemps = $package }
            if ($cpuTemps.Count -gt 0 -and $null -eq $result.CpuTemperature) {
                $result.CpuTemperature = [double]($cpuTemps | Measure-Object Value -Maximum).Maximum
                $result.CpuSource = "$provider (hottest package/core sensor)"
                $result.CpuStatus = 'Ready'
            }
            # Keep all GPU values tied to one adapter, including on multi-GPU hosts.
            $gpuParent = $sensors | Where-Object { $_.Parent -match '/gpu-' } | Select-Object -ExpandProperty Parent -Unique | Sort-Object | Select-Object -First 1
            if ($gpuParent) {
                # A later provider can select another adapter. Never retain
                # readings from the previous provider when a field is absent.
                foreach ($key in @('GpuUsage','GpuTemperature','VramUsedGB','VramTotalGB')) { $result[$key] = $null }
                if($IncludeLabels){$result.GpuClockMhz=$null;$result.VramClockMhz=$null}
                $gpuSensors = @($sensors | Where-Object { $_.Parent -eq $gpuParent })
                foreach ($mapping in @(
                    @{ Key = 'GpuUsage'; Type = 'Load'; Name = '^GPU Core$'; Scale = 1 },
                    @{ Key = 'GpuTemperature'; Type = 'Temperature'; Name = '^GPU Core$'; Scale = 1 },
                    @{ Key = 'GpuClockMhz'; Type = 'Clock'; Name = '^GPU Core$'; Scale = 1 },
                    @{ Key = 'VramClockMhz'; Type = 'Clock'; Name = '^GPU Memory$'; Scale = 1 },
                    @{ Key = 'VramUsedGB'; Type = 'SmallData'; Name = '^GPU Memory Used$'; Scale = 1024 },
                    @{ Key = 'VramTotalGB'; Type = 'SmallData'; Name = '^GPU Memory Total$'; Scale = 1024 }
                )) {
                    if(-not $result.Contains($mapping.Key)){continue}
                    $sensor = $gpuSensors | Where-Object { $_.SensorType -eq $mapping.Type -and $_.Name -match $mapping.Name } | Select-Object -First 1
                    if ($sensor -and $null -ne $sensor.Value -and $sensor.Value -ge 0 -and [double]$sensor.Value -lt [double]::PositiveInfinity) {
                        $result[$mapping.Key] = [double]$sensor.Value / $mapping.Scale
                    }
                }
                $result.GpuName = $gpuParent
                $result.Source = $provider
            }
            # A CPU-only provider should not hide the next provider's GPU clocks.
            if ($result.CpuStatus -eq 'Ready' -and (!$IncludeLabels -or $gpuParent)) { break }
        } catch { }
    }

    if ($null -eq $result.CpuTemperature) {
        $native = if ($MonitorCpu) { $MonitorCpu } else { Get-EccNativeCpuTemperature }
        $result.CpuTemperature = $native.Temperature
        $result.CpuStatus = $native.Status
        $result.CpuDetail = $native.Detail
        if ($native.Status -eq 'Ready') { $result.CpuSource = $native.Source }
    }

    # Optional helper outcomes never turn missing/failed readings into a valid
    # zero. Selected-row behavior is preserved; receipt chronology is separate
    # from SampledAt and does not establish provider measurement freshness.
    $result.GpuProbe=_InvokeEccGpuProbe $result
    [pscustomobject]$result
}

Export-ModuleMember -Function Get-EccHardwareSnapshot,Close-EccHardwareSensors,Complete-EccHardwareSensors,Initialize-EccHardwareOwnership

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.HardwareMetrics' $script:eccImportClock $false}
