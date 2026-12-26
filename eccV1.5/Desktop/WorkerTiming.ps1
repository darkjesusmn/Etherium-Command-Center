# Keep only fixed operation labels and numeric totals. The native host owns journal I/O.
$script:eccWork=@{}
[AppDomain]::CurrentDomain.SetData('Ecc.WorkerTiming',$script:eccWork)
function Complete-EccSpan([string]$Name,[Diagnostics.Stopwatch]$Clock,[bool]$Failed) {
    try{
        $elapsed=$Clock.Elapsed.TotalMilliseconds
        $stat=$script:eccWork[$Name]
        if(!$stat){$stat=@{calls=0;errors=0;ms=0.0};$script:eccWork[$Name]=$stat}
        $stat.calls++
        $stat.errors+=[int]$Failed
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
