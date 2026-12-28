# Standalone tools may run without the WebView host or its journal.
function Write-EccOperatorLog {
    param([string]$Action,[string]$Level,[string]$Message,[double]$Elapsed=0)
    try {
        $dir=Join-Path (Split-Path -Parent $PSScriptRoot) 'Logs\Utilities'
        $file=Join-Path $dir ('Operator-'+[datetime]::UtcNow.ToString('yyyyMMdd')+'.jsonl')
        if($file -notmatch '^[a-z]:\\' -or [IO.DriveInfo]::new($file.Substring(0,3)).DriveType -ne 'Fixed'){return}
        $part=$file.Substring(0,3)
        foreach($name in $file.Substring(3).Split('\')){
            $part=[IO.Path]::Combine($part,$name)
            try{if([IO.File]::GetAttributes($part) -band [IO.FileAttributes]::ReparsePoint){return}}
            catch [IO.FileNotFoundException]{continue}
            catch [IO.DirectoryNotFoundException]{continue}
        }
        [void][IO.Directory]::CreateDirectory($dir)
        $line=[ordered]@{utc=[datetime]::UtcNow.ToString('o');pid=$PID;action=$Action;level=$Level;message=$Message;ms=[math]::Round($Elapsed,2)
            request=$script:operatorRequest;parent=$script:operatorParent;source=$script:operatorSource;attempt=1;outcome=$script:operatorResult;queueMs=0;skipped=0;retries=0;drops=$script:operatorDrops}|ConvertTo-Json -Compress
        [IO.File]::AppendAllText($file,$line+[Environment]::NewLine)
    } catch { $script:operatorDrops++;Write-Verbose 'The standalone utility journal was unavailable.' }
}
function Start-EccOperatorLog($Action,[string]$ParentRequest=''){
    $script:operatorRequest=[guid]::NewGuid().ToString('N')
    $script:operatorParent=if($ParentRequest -cmatch '\A[a-f0-9]{32}\z'){$ParentRequest}else{''}
    $script:operatorDrops=0
    $script:operatorResult='started'
    $script:operatorSource=switch($Action){
        'Check processor temperature sensors' {'CheckCpuSensors.ps1'}
        'Create the ECC shortcut' {'CreateEccShortcut.ps1'}
        'Prepare the diagnostic report' {'ReadDiagnostics.ps1'}
        'Match gaps to resource and delivery samples' {'DiagnosticGapContext.psm1'}
        'Match interface work to recorded gaps' {'DiagnosticUiSpanContext.psm1'}
        'Start Classic ECC' {'Launch.ps1'}
        'Check Classic component' {'Launch.ps1'}
        default {'OperatorTrace.ps1'}
    }
    Write-EccOperatorLog $Action DEBUG 'Entered the standalone utility.'
    Write-EccOperatorLog $Action CONTEXT $Action
    [Diagnostics.Stopwatch]::StartNew()
}
function Stop-EccOperatorLog($Action,$Clock,$Failure){
    $Clock.Stop()
    if($Failure){
        $script:operatorResult='failed'
        $cause=$Failure.Exception.GetBaseException()
        $reason=if($cause -is [UnauthorizedAccessException]){'access-denied'}elseif($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){'missing'}elseif(($cause.HResult -band 65535) -eq 1223){$script:operatorResult='cancelled';'approval-declined'}else{'operation-incomplete'}
        $next=switch($script:operatorSource){
            'CheckCpuSensors.ps1' {'Check Logs\cpu-sensor-diagnostic.json and Windows administrator approval. Missing readings are unavailable.'}
            'CreateEccShortcut.ps1' {'Open the destination folder and inspect the shortcut target before trying Create ECC shortcut.bat again.'}
            'ReadDiagnostics.ps1' {'Verify the selected recording exists and the report destination is writable before rerunning ReadDiagnostics.ps1.'}
            'DiagnosticGapContext.psm1' {'Gap analysis incomplete. Keep the original recording. Check gap and delivery timestamps, rerun ReadDiagnostics.ps1 and verify ui-gap-context.csv.'}
            'DiagnosticUiSpanContext.psm1' {'UI span analysis incomplete. Keep the original recording. Check paired IDs and UI thread markers, rerun ReadDiagnostics.ps1 and verify ui-gap-spans.csv.'}
            'Launch.ps1' {'Inspect the last startup stage and check Task Manager for ECC before reopening Start.bat.'}
            default {'Check the utility output before retrying.'}
        }
        Write-EccOperatorLog $Action ERROR "reason=$reason. $next"
    }elseif($script:operatorResult -eq 'started'){$script:operatorResult='returned'}
    Write-EccOperatorLog $Action CONTEXT "Utility outcome=$script:operatorResult."
    Write-EccOperatorLog $Action PERF 'Time spent in this operation.' $Clock.Elapsed.TotalMilliseconds
}
