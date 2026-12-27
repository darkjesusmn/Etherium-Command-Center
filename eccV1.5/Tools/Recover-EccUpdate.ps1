#requires -Version 5.1
[CmdletBinding()]
param([switch]$Rollback,[string]$Version='')
$action=if($Rollback){'Rollback'}else{'Recover'}
& "$PSScriptRoot\EccUpdateWorker.ps1" -Root (Split-Path $PSScriptRoot) -HostPid 0 -Action $action -Version $Version -Token ([guid]::NewGuid().ToString('N'))
