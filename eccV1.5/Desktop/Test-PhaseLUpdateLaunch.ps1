#requires -Version 5.1
# Exercise the launcher's actual consent branch without asking Windows for elevation.
[CmdletBinding()]
param()
$ErrorActionPreference='Stop'
$timer=[Diagnostics.Stopwatch]::StartNew()
$originalToken=$env:ECC_UPDATE_TOKEN
$source=Join-Path $PSScriptRoot 'Start-Preview.ps1'
$root=Split-Path $PSScriptRoot
$events=[Collections.Generic.List[string]]::new()
function Write-SetupLog([string]$Text) { $events.Add($Text) }
function LocalPath([string]$path) {
    # Substitute the two sensor functions only. No real monitor or game is launched.
    if ($path -like '*\PerformanceBridge.ps1') {return $script:stub}
    if ($path -like '*\Modules*') {return $script:fixture}
    return $path
}
function Set-Stage($number,$text){ $script:promptCount++ }
try {
    Write-Verbose '[DEBUG] Parsing the desktop startup script for the optional monitor step.'
    $parseErrors=$null
    $tree=[Management.Automation.Language.Parser]::ParseFile($source,[ref]$null,[ref]$parseErrors)
    if($parseErrors){throw $parseErrors[0].Message}
    $guards=@($tree.FindAll({param($node)
        $node -is [Management.Automation.Language.IfStatementAst] -and
        $node.Clauses[0].Item1.Extent.Text -eq '!$monitorAttempted'
    },$true))
    if($guards.Count -ne 1){throw 'Expected one monitor startup gate. Check the launch script before updating the test.'}
    $fixture=Join-Path $PSScriptRoot ('Host\obj\launch-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($fixture)
    $branch=Join-Path $fixture 'Consent.ps1'
    [IO.File]::WriteAllText($branch,$guards[0].Extent.Text)
    $stub=Join-Path $fixture 'PerformanceBridge.ps1'
    [IO.File]::WriteAllText($stub,@'
function Test-EccMonitorAdmin { return $admin }
function Start-EccMonitor {
    $script:launchCount++
    if ($declined) {throw 'Simulated denied consent.'}
    return 'started'
}
'@)
    Write-Verbose '[CONTEXT] Checking ordinary startup, denied consent and the time-limited update restart.'
    foreach($case in 'normal','denied','health','admin','admin-health'){
        $env:ECC_UPDATE_TOKEN=if($case -like '*health'){[guid]::NewGuid().ToString('N')}else{$null}
        $admin=$case -like 'admin*'
        $declined=$case -eq 'denied'
        $script:promptCount=$script:launchCount=0
        $monitorAttempted=$false
        $monitor=$null
        $events.Clear()
        . $branch
        . $branch
        $expected=[int]($case -in 'normal','denied')
        if(!$monitorAttempted -or $script:promptCount -ne $expected -or $script:launchCount -ne $expected -or
            ($monitor -eq 'started') -ne ($case -eq 'normal')){throw "Unexpected prompt or monitor launch in $case. $events"}
        $log=$events -join ' '
        if($log -notmatch '\[PERF\]' -or ($log -match '\[ERROR\]') -ne $declined){throw "Wrong timing or failure diagnostics in $case."}
        if($case -eq 'health' -and ($log -notmatch '\[DEBUG\]' -or $log -notmatch '\[CONTEXT\].*Reopen ECC normally' -or $log.Contains($env:ECC_UPDATE_TOKEN))){
            throw 'Health launch needs a safe explanation of how to restore advanced counters.'
        }
        Write-Output "$case passed"
    }
}catch{
    Write-Verbose "[ERROR] Monitor startup regression at line $($_.InvocationInfo.ScriptLineNumber). Review Start-Preview.ps1 before packaging."
    throw
}finally{
    $env:ECC_UPDATE_TOKEN=$originalToken
    if($stub -and [IO.File]::Exists($stub)){[IO.File]::Delete($stub)}
    if($branch -and [IO.File]::Exists($branch)){[IO.File]::Delete($branch)}
    if($fixture -and [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete($fixture,$false)}
    Write-Verbose "[PERF] Update startup scenarios completed in $($timer.ElapsedMilliseconds) ms."
}
