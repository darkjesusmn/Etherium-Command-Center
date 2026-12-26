# Standalone tools may run without the WebView host or its journal.
function Write-EccOperatorLog {
    param([string]$Action,[string]$Level,[string]$Message,[double]$Elapsed=0)
    try {
        $dir=Join-Path (Split-Path -Parent $PSScriptRoot) 'Logs\Utilities'
        [void][IO.Directory]::CreateDirectory($dir)
        $file=Join-Path $dir ('Operator-'+[datetime]::UtcNow.ToString('yyyyMMdd')+'.jsonl')
        $line=[ordered]@{utc=[datetime]::UtcNow.ToString('o');pid=$PID;action=$Action;level=$Level;message=$Message;ms=[math]::Round($Elapsed,2)}|ConvertTo-Json -Compress
        [IO.File]::AppendAllText($file,$line+[Environment]::NewLine)
    } catch { Write-Verbose 'The standalone utility journal was unavailable.' }
}
function Start-EccOperatorLog($Action){
    Write-EccOperatorLog $Action DEBUG 'Entered the standalone utility.'
    Write-EccOperatorLog $Action CONTEXT $Action
    [Diagnostics.Stopwatch]::StartNew()
}
function Stop-EccOperatorLog($Action,$Clock,$Failure){
    $Clock.Stop()
    if($Failure){Write-EccOperatorLog $Action ERROR ('Operation failed. '+$Failure.Exception.GetType().Name)}
    Write-EccOperatorLog $Action PERF 'Time spent in this operation.' $Clock.Elapsed.TotalMilliseconds
}
