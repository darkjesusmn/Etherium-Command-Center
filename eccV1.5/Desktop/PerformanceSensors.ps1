$ErrorActionPreference='Stop'
$WarningPreference='SilentlyContinue'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$modules=Join-Path (Split-Path $PSScriptRoot) Modules
$state=@{}
try{
    Import-Module (Join-Path $modules HardwareSetup.psm1) -DisableNameChecking
    $operation=[pscustomobject]@{}
    Add-Member -InputObject $operation ScriptMethod ThrowIfCancellationRequested {}
    Add-Member -InputObject $operation ScriptMethod Report {param($message)
        if($this.LastReport -ne $message){
            [Console]::WriteLine('STEP '+$message)
            Add-Member -InputObject $this NoteProperty LastReport $message -Force
        }
    }
    $path=Join-Path $modules 'HardwareSensors\PawnIO_setup.exe'
    $result=Invoke-EccHardwareSetup $state $path $operation
    [Console]::WriteLine("DONE $($result.Message) Exit $($result.ExitCode).")
}catch{
    $message=$_.Exception.Message
    if($message -match 'cancelled|canceled|1223'){$message='Elevation declined.'}
    elseif($message -notmatch '^(The bundled installer|The sensor driver|CPU sensor installer|Installer launch)'){$message='Sensor setup failed. Check bundled files and Windows permissions.'}
    [Console]::WriteLine('ERROR '+$message)
    exit 1
}finally{
    if($state.HardwareSetupProcess){Complete-EccHardwareSetup $state}
}
