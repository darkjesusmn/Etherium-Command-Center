Import-Module (Join-Path $PSScriptRoot Operations.psm1)

function Write-EccSensorStep {
    param([string]$Action,[string]$Remedy,[long]$Started,[string]$Outcome)
    try{
        $sink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
        if($sink){$sink.Invoke('HardwareSetup.psm1',$Action,$Remedy,$Started,$Outcome)}
    }catch{} # Observer failure must never change installer ownership or replay a step.
}

function Wait-EccSensorExit {
    param($Process,$Operation,[switch]$Installing)
    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $outcome='failed'
    try{
        if($Installing){$Operation.Report('Installing CPU sensor driver; waiting for the installer to exit')}
        while($true){
            $exited=$Process.HasExited
            if($null -eq $exited){throw 'CPU sensor installer exit could not be checked. The installer handle is retained.'}
            if($exited){break}
            if(!$Installing -and $Operation){$Operation.Report('Waiting for CPU sensor installer to finish; driver installation will not be interrupted.')}
            Start-Sleep -Milliseconds 200
        }
        $outcome='completed'
    }finally{
        Write-EccSensorStep 'Wait for the CPU sensor installer to exit' 'ECC retained the installer handle. Check the installer window and retry cleanup before starting setup again.' $started $outcome
    }
}

function Close-EccSensorHandle {
    param([hashtable]$SharedState,$Process,$Operation)
    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $outcome='failed'
    try{
        $Process.Dispose()
        $SharedState.HardwareSetupProcess=$null
        $outcome='completed'
    }finally{
        Write-EccSensorStep 'Release the CPU sensor installer handle after the process exits' 'ECC could not confirm installer handle release. Retry cleanup before starting another sensor setup.' $started $outcome
    }
    Write-EccOperationDebugDecision $Operation 'hardware-installer-released'
}

function Complete-EccHardwareSetup {
    param([hashtable]$SharedState,$Operation)
    $process=$SharedState.HardwareSetupProcess
    if(-not $process){return}
    Wait-EccSensorExit $process $Operation
    Close-EccSensorHandle $SharedState $process $Operation
}
Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)

function Invoke-EccHardwareSetup {
    param([hashtable]$SharedState,[string]$InstallerPath,$Operation)
    $ErrorActionPreference='Stop'
    Complete-EccHardwareSetup $SharedState $Operation
    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $outcome='failed'
    $remedy='ECC could not check the installer file. Check the bundled files and read permissions. No installer was requested.'
    try{
        $Operation.ThrowIfCancellationRequested()
        $Operation.Report('Checking CPU sensor installer integrity')
        Write-EccOperationDebugDecision $Operation 'hardware-integrity-start'
        if((Get-FileHash -LiteralPath $InstallerPath -Algorithm SHA256 -ErrorAction Stop).Hash -ne 'A3A46226C5E2824F4CDD42BE0EECBABFC672C86F7889710F5AB1E6AD385B47A0'){
            $outcome='refused'
            $remedy='The installer hash did not match. Replace the bundled installer from a trusted ECC package before retrying.'
            Write-EccOperationDebugDecision $Operation 'hardware-integrity-refused'
            throw 'The bundled installer failed its integrity check.'
        }
        Write-EccOperationDebugDecision $Operation 'hardware-integrity-accepted'
        $outcome='completed'
    }catch [OperationCanceledException]{$outcome='cancelled';throw}
    finally{Write-EccSensorStep 'Check the CPU sensor installer hash' $remedy $started $outcome}

    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $outcome='failed'
    try{
        $Operation.Report('Checking CPU sensor installer signature')
        if((Get-AuthenticodeSignature -LiteralPath $InstallerPath -ErrorAction Stop).Status -ne 'Valid'){
            $outcome='refused'
            Write-EccOperationDebugDecision $Operation 'hardware-signature-refused'
            throw 'The sensor driver installer signature could not be verified.'
        }
        Write-EccOperationDebugDecision $Operation 'hardware-signature-accepted'
        $outcome='completed'
    }finally{
        Write-EccSensorStep 'Verify the CPU sensor installer signature' 'Signature verification did not succeed. Check the signed ECC package and Windows trust settings before retrying.' $started $outcome
    }

    $started=[Diagnostics.Stopwatch]::GetTimestamp()
    $outcome='failed'
    try{
        $Operation.ThrowIfCancellationRequested()
        $Operation.Report('Requesting permission to install CPU sensor driver')
        $process=Start-Process -FilePath $InstallerPath -ArgumentList '-install' -Verb RunAs -WindowStyle Hidden -PassThru -ErrorAction Stop
        if(-not $process){throw 'Installer launch returned no process handle; installation could not be tracked.'}
        $SharedState.HardwareSetupProcess=$process
        $outcome='completed'
    }catch [OperationCanceledException]{$outcome='cancelled';throw}
    finally{
        Write-EccSensorStep 'Request the CPU sensor installer and retain its process handle' 'ECC could not track the installer launch. Check Windows permissions and whether setup is already running before retrying.' $started $outcome
    }
    Write-EccOperationDebugDecision $Operation 'hardware-installer-owned'
    # An exit wait failure leaves the handle available to the next cleanup call.
    Wait-EccSensorExit $process $Operation -Installing
    try{
        $started=[Diagnostics.Stopwatch]::GetTimestamp()
        $outcome='failed'
        $action='Read the CPU sensor installer exit status'
        $remedy='Windows did not provide an installer exit status. Check the driver installation before retrying.'
        try{
            try{$code=$process.ExitCode}catch{Write-EccInstallerExitDebug $Operation $null;throw}
            Write-EccInstallerExitDebug $Operation $code
            if($null -eq $code){throw 'CPU sensor installer exited, but its exit status was unavailable; success was not confirmed.'}
            if($code -eq 3010){
                $action='Read the CPU sensor installer exit status (restart required)'
                $outcome='completed'
                return @{Success=$true;ExitCode=$code;RebootRequired=$true;Message='CPU sensor installer finished; Windows restart is required.'}
            }
            if($code -ne 0){
                $remedy="The CPU sensor installer reported exit code $([int]$code). Check the installer log and driver status before retrying."
                throw "CPU sensor installer failed with exit code $code."
            }
            $outcome='completed'
            return @{Success=$true;ExitCode=$code;RebootRequired=$false;Message='CPU sensor installer finished. ECC will retry its temperature provider automatically.'}
        }finally{Write-EccSensorStep $action $remedy $started $outcome}
    }finally{Close-EccSensorHandle $SharedState $process $Operation}
}

function Start-EccHardwareSetup {
    param([hashtable]$SharedState,[string]$InstallerPath,[Windows.Forms.Control]$Owner)
    $worker={param($Operation,$Arguments)
        Import-Module $Arguments.ModulePath
        Invoke-EccHardwareSetup $Arguments.SharedState $Arguments.InstallerPath $Operation
    }
    Start-EccOperation -Name 'CPU Sensor Setup' -ResourceKey hardware-setup -Worker $worker -Arguments @{ModulePath=$PSCommandPath;SharedState=$SharedState;InstallerPath=$InstallerPath} -Owner $Owner
}
Export-ModuleMember -Function Start-EccHardwareSetup,Invoke-EccHardwareSetup,Complete-EccHardwareSetup
