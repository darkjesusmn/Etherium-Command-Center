#requires -Version 5.1
[CmdletBinding()]
param([switch]$Rollback,[string]$Version='')
$ErrorActionPreference='Stop'
# A pending recovery is selected by its durable record. Never silently ignore a
# version intended to constrain a manual rollback.
$admission=[Diagnostics.Stopwatch]::StartNew()
$reason=if(!$Rollback -and $PSBoundParameters.ContainsKey('Version')){'Version requires Rollback.'}
    elseif($Rollback -and [string]::IsNullOrWhiteSpace($Version)){'Rollback requires the previous version.'}
if($reason){
    # The worker has not established ownership yet. Use only the console.
    $trace="Recover-EccUpdate.ps1 request=$([guid]::NewGuid().ToString('N'))"
    Write-Verbose "[DEBUG] $trace stage=arguments attempt=1"
    Write-Verbose "[CONTEXT] $trace refused before starting recovery."
    Write-Verbose "[ERROR] $trace $reason Omit both arguments for pending recovery or provide both for manual rollback."
    Write-Verbose "[PERF] $trace totalMs=$($admission.ElapsedMilliseconds) retries=0"
    throw $reason
}
$action=if($Rollback){'Rollback'}else{'Recover'}
& "$PSScriptRoot\EccUpdateWorker.ps1" -Root (Split-Path $PSScriptRoot) -HostPid 0 -Action $action -Version $Version -Token ([guid]::NewGuid().ToString('N'))
