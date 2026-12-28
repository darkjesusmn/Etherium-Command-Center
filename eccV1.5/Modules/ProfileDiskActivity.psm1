if(-not ('Ecc.ProfileDiskActivity' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot ProfileDiskActivity.cs) -ReferencedAssemblies System.Core}
function New-EccProfileDiskActivity {
    param([double]$StartSeconds=([double][Diagnostics.Stopwatch]::GetTimestamp()/[Diagnostics.Stopwatch]::Frequency))
    # Keep the operation result and original exception independent of REC.
    $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
    $classicOutcome='completed'
    try{
        [Ecc.ProfileDiskActivity]::new($StartSeconds)
    }catch{
        $classicOutcome=if($_.Exception.GetBaseException() -is [OperationCanceledException]){'cancelled'}else{'failed'}
        throw
    }finally{
        try{
            $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
            if($classicSink){$classicSink.Invoke('ProfileDiskActivity.psm1','Create the interval ledger for disk activity','The disk baseline could not be created. Verify a finite nonnegative start time and restart sampling. Treat the missing interval as unknown.',$classicStart,$classicOutcome)}
        }catch{}
    }
}
Export-ModuleMember -Function New-EccProfileDiskActivity
