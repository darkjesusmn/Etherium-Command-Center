[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1" -PortableRoot $Root
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
try{
    . (Join-Path $PSScriptRoot LocalGuards.ps1)
    $Root=LocalPath $Root
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    $loadingTypes=$true
    [void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'Host\bin\Portable\Ecc.ProfileTypes.dll')))
    $loadingTypes=$false
    $manager=Import-Module (Join-Path $modules ProfileManager.psm1) -PassThru -DisableNameChecking
    . (Join-Path $PSScriptRoot CommandBridge.ps1)
    . (Join-Path $PSScriptRoot DesktopImages.ps1)
    $request=ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
    $reply=@{ok=$true;result=(Get-DesktopCommandCatalog $request)}
}catch{
    $message=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{"Could not load this command catalog. Check the profile and local catalog files. (line $($_.InvocationInfo.ScriptLineNumber))"}
    $reply=@{ok=$false;error=$message}
    # Distinguish the packaged dependency from the user's selected profile.
    if($loadingTypes){$reply.typesFailure=Get-EccLocalFailureKind $_.Exception}
}
$reply.work=$script:eccWork
$reply.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$reply.setupMs=$eccSetupMs
[Console]::WriteLine((ConvertTo-Json -InputObject $reply -Depth 10 -Compress))
