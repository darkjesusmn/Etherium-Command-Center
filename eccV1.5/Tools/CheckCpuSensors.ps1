# Read-only CPU sensor diagnostic. Does not start/stop servers or install drivers.
param([switch]$NoPause)
function Get-EccCpuDiagnosticFailureType {
    param([Exception]$Failure)
    # PowerShell method invocation wraps the underlying sensor exception.
    while ($Failure -and $Failure.InnerException -and
        ($Failure -is [Management.Automation.RuntimeException] -or $Failure -is [Reflection.TargetInvocationException])) {
        $Failure = $Failure.InnerException
    }
    if ($Failure -is [ObjectDisposedException]) { return 'object_disposed' }
    if ($Failure -is [UnauthorizedAccessException]) { return 'access_denied' }
    if ($Failure -is [IO.IOException]) { return 'io' }
    if ($Failure -is [InvalidOperationException]) { return 'invalid_operation' }
    return 'other'
}

function Get-EccCpuDiagnosticEnvironment {
    param([string]$Root)
    $service = Get-Service -Name PawnIO -ErrorAction SilentlyContinue
    $null = [Reflection.Assembly]::LoadFrom((Join-Path $Root 'Modules\HardwareSensors\LibreHardwareMonitorLib.dll'))
    return @{
        Driver = if ($service) { [string]$service.Status } else { 'Service not found' }
        DriverVersion = [string][LibreHardwareMonitor.PawnIo.PawnIo]::Version
        CpuName = [string](Get-ItemProperty -LiteralPath 'HKLM:\HARDWARE\DESCRIPTION\System\CentralProcessor\0' -Name ProcessorNameString).ProcessorNameString
    }
}

function New-EccCpuDiagnosticComputer { New-Object LibreHardwareMonitor.Hardware.Computer }
function New-EccCpuDiagnosticLegacy { New-Object LibreHardwareMonitor.PawnIo.AmdFamily10 }
function Wait-EccCpuDiagnosticSample { Start-Sleep -Milliseconds 500 }
function Write-EccCpuDiagnosticText {
    param([string]$Path,[object]$Text)
    $portable=Split-Path -Parent $PSScriptRoot
    Assert-EccToolRoot $portable
    if([IO.Path]::GetDirectoryName($Path) -ine "$portable\Logs"){throw 'Use the portable ECC Logs folder.'}
    Assert-EccBackupPath $Path
    $Text | Set-Content -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop
}

function Invoke-EccCpuSensorDiagnostic {
    param([string]$Root,[string]$ReportDirectory,[bool]$Admin)

    $report = [ordered]@{ Time = (Get-Date).ToString('o'); Admin = $Admin; Bitness = [IntPtr]::Size * 8; Driver = $null; Samples = @(); Error = $null;
        CollectionOutcome='not_started'; LegacyCollectionOutcome='not_requested';
        Cleanup=@{Computer=@{Acquired=$false;Opened=$false;CloseOutcome='not_acquired';FailureType='none'};LegacyAmd=@{Acquired=$false;CloseOutcome='not_acquired';FailureType='none'}};
        ReportWrite=@{Attempted=$false;Completed=$false;FailureType='none';Observation='not_attempted'} }
    $computer = $null
    try {
        $environment = Get-EccCpuDiagnosticEnvironment -Root $Root
        $report.Driver = $environment.Driver
        $report.DriverVersion = $environment.DriverVersion
        $report.CpuName = $environment.CpuName
        $computer = New-EccCpuDiagnosticComputer
        $report.Cleanup.Computer.Acquired = $true
        $computer.IsCpuEnabled = $true
        $computer.Open()
        $report.Cleanup.Computer.Opened = $true
        $report.CpuEnabled = $computer.IsCpuEnabled
        $report.HardwareCount = @($computer.Hardware).Count
        Write-EccCpuDiagnosticText -Path (Join-Path $ReportDirectory 'cpu-detection-report.txt') -Text ($computer.GetReport())
        for ($i = 0; $i -lt 3; $i++) {
            foreach ($cpu in $computer.Hardware) {
                $cpu.Update()
                $report.Samples += [pscustomobject]@{ Sample = $i; Name = $cpu.Name; Type = [string]$cpu.HardwareType;
                    Implementation = $cpu.GetType().FullName;
                    Sensors = @($cpu.Sensors | Where-Object { [string]$_.SensorType -eq 'Temperature' } | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Value = $_.Value; Identifier = [string]$_.Identifier } }) }
                if ($i -eq 2) { Write-EccCpuDiagnosticText -Path (Join-Path $ReportDirectory 'cpu-sensor-registers.txt') -Text ($cpu.GetReport()) }
            }
            Wait-EccCpuDiagnosticSample
        }
        if ($report.CpuName -match 'FX\D*8350') {
            $legacy = $null
            $report.LegacyCollectionOutcome='started'
            try {
                $legacy = New-EccCpuDiagnosticLegacy
                $report.Cleanup.LegacyAmd.Acquired = $true
                $report.LegacyAmdReads = @(for ($i = 0; $i -lt 3; $i++) {
                    $raw = $legacy.ReadMiscCtl(0, [uint32]0xA4)
                    [pscustomobject]@{ Register = ('0x{0:X8}' -f $raw); RawTemperatureField = (($raw -shr 21) -band 0x7FF) }
                    Wait-EccCpuDiagnosticSample
                })
                $report.LegacyCollectionOutcome='completed'
            } catch { $report.LegacyAmdError = $_.Exception.Message; $report.LegacyCollectionOutcome='failed' }
            finally {
                if ($legacy) {
                    try { $legacy.Close(); $report.Cleanup.LegacyAmd.CloseOutcome='released' }
                    catch { $report.Cleanup.LegacyAmd.CloseOutcome='unconfirmed'; $report.Cleanup.LegacyAmd.FailureType=Get-EccCpuDiagnosticFailureType $_.Exception }
                }
                $legacy=$null
            }
        }
        $report.CollectionOutcome='completed'
    } catch { $report.Error = $_.Exception.ToString(); $report.CollectionOutcome='failed' }
    finally {
        if ($computer) {
            try { $computer.Close(); $report.Cleanup.Computer.CloseOutcome='released' }
            catch { $report.Cleanup.Computer.CloseOutcome='unconfirmed'; $report.Cleanup.Computer.FailureType=Get-EccCpuDiagnosticFailureType $_.Exception }
        }
        $computer=$null
        $report.ReportWrite.Attempted=$true
        # A file cannot confirm its own final write returned. Store that boundary
        # explicitly; only the returned in-memory receipt observes completion.
        $report.ReportWrite.Completed=$null
        $report.ReportWrite.Observation='serialization_before_write'
        try {
            # Retain original errors only for the in-process caller.
            $snapshot=[ordered]@{}
            foreach($name in $report.Keys){$snapshot[$name]=$report[$name]}
            if($report.Error){$snapshot.Error='sensor-collection-failed'}
            if($report.LegacyAmdError){$snapshot.LegacyAmdError='legacy-sensor-collection-failed'}
            Write-EccCpuDiagnosticText -Path (Join-Path $ReportDirectory 'cpu-sensor-diagnostic.json') -Text ($snapshot | ConvertTo-Json -Depth 8)
            $report.ReportWrite.Completed=$true
            $report.ReportWrite.Observation='write_returned'
        } catch {
            $report.ReportWrite.Completed=$false
            $report.ReportWrite.Observation='write_failed'
            $report.ReportWrite.FailureType=Get-EccCpuDiagnosticFailureType $_.Exception
        }
    }
    return $report
}

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\EccUpdateBackup.ps1"
$root = Split-Path -Parent $PSScriptRoot
Assert-EccToolRoot $root
Assert-EccBackupPath "$root\Modules\HardwareSensors\LibreHardwareMonitorLib.dll"
$logDir = Join-Path $root 'Logs'
foreach($name in 'cpu-detection-report.txt','cpu-sensor-registers.txt','cpu-sensor-diagnostic.json'){
    Assert-EccBackupPath "$logDir\$name"
}
$operatorTraceFile=Join-Path $PSScriptRoot OperatorTrace.ps1
$operatorAction='Check processor temperature sensors'
$operatorClock=$null
$operatorFailure=$null
if(Test-Path -LiteralPath $operatorTraceFile){
    . $operatorTraceFile
    $operatorClock=Start-EccOperatorLog $operatorAction
}
try {
$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $admin) {
    Start-Process "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -WorkingDirectory $root -Verb RunAs -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath)
    $script:operatorResult='elevation-requested'
    exit
}
Initialize-EccUpdateTemp $root
[void][IO.Directory]::CreateDirectory($logDir)
$report = Invoke-EccCpuSensorDiagnostic -Root $root -ReportDirectory $logDir -Admin $admin
if($operatorClock -and (!$report.ReportWrite.Completed -or $report.CollectionOutcome -eq 'failed' -or $report.LegacyCollectionOutcome -eq 'failed' -or $report.Cleanup.Computer.CloseOutcome -eq 'unconfirmed' -or $report.Cleanup.LegacyAmd.CloseOutcome -eq 'unconfirmed')){
    $script:operatorResult='incomplete'
    Write-EccOperatorLog $operatorAction ERROR "collection=$($report.CollectionOutcome) legacy=$($report.LegacyCollectionOutcome) cleanup=$($report.Cleanup.Computer.CloseOutcome) legacyCleanup=$($report.Cleanup.LegacyAmd.CloseOutcome) report=$($report.ReportWrite.Observation). Check Logs\cpu-sensor-diagnostic.json and administrator approval. Missing readings are unavailable."
}
if (-not $report.ReportWrite.Completed) {
    Write-Host ('CPU diagnostic report was not saved; write outcome='+$report.ReportWrite.FailureType+'. Collection and sensor cleanup evidence remain in memory only.') -ForegroundColor Yellow
}
Write-Host ('CPU diagnostic collection='+$report.CollectionOutcome+'; computer cleanup='+$report.Cleanup.Computer.CloseOutcome+'; report write='+$(if($report.ReportWrite.Completed){'completed'}else{'unconfirmed'})+'. ECC and game servers were not stopped.')
} catch {
    $operatorFailure=$_
    throw
} finally {
    if($operatorClock){Stop-EccOperatorLog $operatorAction $operatorClock $operatorFailure}
}
if(!$NoPause){Read-Host 'Press Enter to close'}
