Import-Module (Join-Path $PSScriptRoot Operations.psm1)

function Complete-EccHardwareSetup {
    param([hashtable]$SharedState,$Operation)
    $process=$SharedState.HardwareSetupProcess
    if(-not $process){return}
    while(-not $process.HasExited){
        if($Operation){$Operation.Report('Waiting for CPU sensor installer to finish; driver installation will not be interrupted.')}
        Start-Sleep -Milliseconds 200
    }
    $process.Dispose()
    $SharedState.HardwareSetupProcess=$null
    Write-EccOperationDebugDecision $Operation 'hardware-installer-released'
}
Import-Module (Join-Path $PSScriptRoot ActivityDebug.psm1)

function Invoke-EccHardwareSetup {
    param([hashtable]$SharedState,[string]$InstallerPath,$Operation)
    $ErrorActionPreference='Stop'
    Complete-EccHardwareSetup $SharedState $Operation
    $Operation.ThrowIfCancellationRequested()
    $Operation.Report('Checking CPU sensor installer integrity')
    Write-EccOperationDebugDecision $Operation 'hardware-integrity-start'
    if((Get-FileHash -LiteralPath $InstallerPath -Algorithm SHA256 -ErrorAction Stop).Hash -ne 'A3A46226C5E2824F4CDD42BE0EECBABFC672C86F7889710F5AB1E6AD385B47A0'){Write-EccOperationDebugDecision $Operation 'hardware-integrity-refused';throw 'The bundled installer failed its integrity check.'}
    Write-EccOperationDebugDecision $Operation 'hardware-integrity-accepted'
    $Operation.Report('Checking CPU sensor installer signature')
    if((Get-AuthenticodeSignature -LiteralPath $InstallerPath -ErrorAction Stop).Status -ne 'Valid'){Write-EccOperationDebugDecision $Operation 'hardware-signature-refused';throw 'The sensor driver installer signature could not be verified.'}
    Write-EccOperationDebugDecision $Operation 'hardware-signature-accepted'
    $Operation.ThrowIfCancellationRequested()
    $Operation.Report('Requesting permission to install CPU sensor driver')
    $process=Start-Process -FilePath $InstallerPath -ArgumentList '-install' -Verb RunAs -WindowStyle Hidden -PassThru -ErrorAction Stop
    if(-not $process){throw 'Installer launch returned no process handle; installation could not be tracked.'}
    $SharedState.HardwareSetupProcess=$process
    Write-EccOperationDebugDecision $Operation 'hardware-installer-owned'
    try{
        $Operation.Report('Installing CPU sensor driver; waiting for the installer to exit')
        while(-not $process.HasExited){Start-Sleep -Milliseconds 200}
        try{$code=$process.ExitCode}catch{Write-EccInstallerExitDebug $Operation $null;throw}
        Write-EccInstallerExitDebug $Operation $code
        if($null -eq $code){throw 'CPU sensor installer exited, but its exit status was unavailable; success was not confirmed.'}
        if($code -eq 3010){return @{Success=$true;ExitCode=$code;RebootRequired=$true;Message='CPU sensor installer finished; Windows restart is required.'}}
        if($code -ne 0){throw "CPU sensor installer failed with exit code $code."}
        return @{Success=$true;ExitCode=$code;RebootRequired=$false;Message='CPU sensor installer finished. ECC will retry its temperature provider automatically.'}
    }finally{Complete-EccHardwareSetup $SharedState $Operation}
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
