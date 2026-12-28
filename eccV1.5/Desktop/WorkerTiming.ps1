# Keep only fixed operation labels and numeric totals. The native host owns journal I/O.
$script:eccWork=@{}
[AppDomain]::CurrentDomain.SetData('Ecc.WorkerTiming',$script:eccWork)
function Complete-EccSpan([string]$Name,[Diagnostics.Stopwatch]$Clock,$Failed) {
    try{
        $elapsed=$Clock.Elapsed.TotalMilliseconds
        $stat=$script:eccWork[$Name]
        if(!$stat){$stat=@{calls=0;errors=0;ms=0.0};$script:eccWork[$Name]=$stat}
        $stat.calls++
        # An exception can include the entire script, private paths or a
        # credential. Keep only a fixed classification and a numeric position.
        # Older module probes supply a boolean and still share these totals.
        if($Failed){
            $stat.errors++
            if($Failed -is [System.Management.Automation.ErrorRecord]){
                $cause=$Failed.Exception.GetBaseException()
                $stat.failure=if($cause -is [UnauthorizedAccessException]){'denied'}
                    elseif($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){'missing'}
                    elseif($cause -is [OperationCanceledException]){'cancelled'}
                    elseif($cause -is [TimeoutException]){'timeout'}
                    elseif($cause -is [IO.InvalidDataException] -or $cause -is [FormatException]){'invalid'}
                    elseif($cause -is [IO.IOException]){'io'}
                    else{'exception'}
                $stat.line=[int]$Failed.InvocationInfo.ScriptLineNumber
            }
        }
        $stat.ms+=$elapsed
    }catch{
        # A diagnostic error must never change the result of the operation.
        $script:eccWork['InstrumentationFailure']=@{calls=1;errors=1;ms=0}
    }
}
# Only the dedicated desktop worker process installs this collector. Shared
# modules still load independently when imported by the legacy shell.
[AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',{
    param($name,$clock,$failed)
    Complete-EccSpan $name $clock $failed
})
