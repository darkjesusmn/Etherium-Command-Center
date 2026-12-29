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
    if ($case -eq 'badfiles-health' -and $path -like '*\WorkerTiming.ps1') {throw 'Simulated path refusal'}
    if ($path -like '*\PerformanceBridge.ps1') {return $script:stub}
    if ($path -like '*\Modules*') {return $script:fixture}
    return $path
}
function Set-Stage($number,$text){ $script:promptCount++ }
function Start-Process {
    param($FilePath,$ArgumentList,$Verb,$WindowStyle,$WorkingDirectory,[switch]$PassThru,$ErrorAction)
    $script:launchCount++
    $script:requestedArgs=$ArgumentList
    if($Verb -ne 'RunAs' -or $WindowStyle -ne 'Hidden' -or !$PassThru){throw 'Incorrect monitor invocation'}
    if($declined){throw [ComponentModel.Win32Exception]::new(1223)}
    if($case -eq 'exitduring-health'){$child.HasExited=$true}
    return [Diagnostics.Process]::GetCurrentProcess()
}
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
    $after=$tree.Find({param($n)
        $n -is [Management.Automation.Language.IfStatementAst] -and
        $n.Clauses[0].Item1.Extent.Text -like '$monitorDeferred -and *'
    },$true)
    $files=$tree.Find({param($n)
        $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-EccMonitorFiles'
    },$true)
    $share=$tree.Extent.Text.IndexOf("['ECC_METRICS_KEY']="+'$monitor.Key')
    $spawn=$tree.Extent.Text.IndexOf('$child=[Diagnostics.Process]::Start($info)')
    $ready=$tree.Extent.Text.IndexOf('while (!$ready.WaitOne(120))')
    $disposed=$tree.Extent.Text.IndexOf('$splash.Dispose()')
    if(!$after -or !$files -or $share -lt $guards[0].Extent.EndOffset -or $spawn -lt $share -or
        $ready -lt $spawn -or $disposed -lt $ready -or $after.Extent.StartOffset -lt $disposed){
        throw 'Share the channel before launch and request elevation only after the ready signal and splash disposal.'
    }
    $fixture=Join-Path $PSScriptRoot ('Host\obj\launch-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($fixture)
    $branch=Join-Path $fixture 'Consent.ps1'
    $post=Join-Path $fixture 'AfterReady.ps1'
    $restart=$tree.Find({param($node)
        $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$workerRestart'
    },$true)
    if(!$restart){throw 'Could not locate the launcher restart decision.'}
    $updateReady=$null
    [IO.File]::WriteAllText($branch,(@($files.Extent.Text,$restart.Extent.Text,$guards[0].Extent.Text) -join [Environment]::NewLine))
    [IO.File]::WriteAllText($post,$after.Extent.Text)
    $realBridge=Join-Path $PSScriptRoot 'PerformanceBridge.ps1'
    $stub=Join-Path $fixture 'PerformanceBridge.ps1'
    [IO.File]::WriteAllText($stub,@'
. $realBridge
function Test-EccMonitorAdmin { return $admin }
'@)
    Write-Verbose '[CONTEXT] Exercising private channel handoff with simulated Windows consent and no real helper.'
    foreach($case in 'normal','denied','health','admin','admin-health','denied-health','exited-health','exitduring-health','badfiles-health'){
        $env:ECC_UPDATE_TOKEN=if($case -like '*health'){[guid]::NewGuid().ToString('N')}else{$null}
        $token=$env:ECC_UPDATE_TOKEN
        $admin=$case -like 'admin*'
        $declined=$case -like 'denied*'
        $child=[pscustomobject]@{HasExited=$case -eq 'exited-health'}
        $script:promptCount=$script:launchCount=0
        $script:requestedArgs=''
        $monitorAttempted=$monitorDeferred=$monitorDeclined=$false
        $monitor=$null
        $events.Clear()
        try{
            . $branch
            . $branch
            $expected=[int]($case -in 'normal','denied')
            if(!$monitorAttempted -or $script:promptCount -ne $expected -or $script:launchCount -ne $expected){
                throw "Unexpected prompt before readiness in $case."
            }
            $key=$monitor.Key
            if($token -and !$admin -and (!$key -or !$monitorDeferred -or !$monitor.View.ReadInt32(20))){
                throw "Missing pending channel in $case."
            }
            . $post
            . $post
            $asked=$case -in 'normal','denied','health','denied-health','exitduring-health'
            $failure=$declined -or $case -eq 'badfiles-health'
            if($script:launchCount -ne [int]$asked){throw "Unexpected prompt count in $case."}
            if($case -in 'normal','health','exitduring-health'){
                if(!$key -or $monitor.Key -ne $key -or !$script:requestedArgs.Contains("-MonitorKey $key -MonitorOwner $PID") -or
                    $monitor.View.ReadInt32(16) -ne $PID -or $monitor.View.ReadInt32(20) -or
                    [bool]$monitor.View.ReadInt32(4) -ne $child.HasExited){throw "Invalid monitor handoff in $case."}
            }elseif($token -and $failure){
                if(!$monitorDeclined -or !$monitor.View.ReadInt32(4) -or $monitor.View.ReadInt32(20)){throw "No local fallback in $case."}
            }elseif(($admin -or !$token) -and $monitor){throw "Unexpected monitor in $case."}
            $log=$events -join ' '
            if($log -notmatch '\[PERF\]' -or ($log -match '\[ERROR\]') -ne $failure -or
                ($token -and $log.Contains($token)) -or ($key -and $log.Contains($key))){throw "Unsafe or incomplete diagnostics in $case."}
            if($case -eq 'denied-health' -and $log -notmatch 'Windows approval was cancelled'){throw 'Cancellation was not explained.'}
            if($token -and !$admin -and ($log -notmatch '\[DEBUG\]' -or $log -notmatch '\[CONTEXT\]')){throw "Missing handoff diagnostics in $case."}
        }finally{if($monitor){Stop-EccMonitor $monitor}}
        Write-Output "$case passed"
    }
}catch{
    Write-Verbose "[ERROR] Monitor startup regression at line $($_.InvocationInfo.ScriptLineNumber). Review Start-Preview.ps1 before packaging."
    throw
}finally{
    $env:ECC_UPDATE_TOKEN=$originalToken
    if($stub -and [IO.File]::Exists($stub)){[IO.File]::Delete($stub)}
    if($branch -and [IO.File]::Exists($branch)){[IO.File]::Delete($branch)}
    if($post -and [IO.File]::Exists($post)){[IO.File]::Delete($post)}
    if($fixture -and [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete($fixture,$false)}
    Write-Verbose "[PERF] Update startup scenarios completed in $($timer.ElapsedMilliseconds) ms."
}
