$samplerReport=[AppDomain]::CurrentDomain.GetData('Ecc.SamplerReport')
$samplerStart=[Diagnostics.Stopwatch]::GetTimestamp()
$samplerFailed=$true
try{
if(-not ('Ecc.DiskTraceSession' -as [type])){Add-Type -LiteralPath @((Join-Path $PSScriptRoot DiskTraceSession.cs),(Join-Path $PSScriptRoot DiskTraceConsumer.cs),(Join-Path $PSScriptRoot DiskTraceDecoder.cs),(Join-Path $PSScriptRoot DiskTraceCorrelation.cs),(Join-Path $PSScriptRoot DiskProcessIdentity.cs),(Join-Path $PSScriptRoot ProfileDiskActivity.cs),(Join-Path $PSScriptRoot ProfileDiskCapture.cs),(Join-Path $PSScriptRoot RollingProfileDiskAccounting.cs),(Join-Path $PSScriptRoot ContinuousProfileDiskCapture.cs)) -ReferencedAssemblies System.Core}
if(-not ('Ecc.DiskTraceConsumer' -as [type]) -or -not ('Ecc.DiskTraceDecoder' -as [type]) -or -not ('Ecc.DiskTraceCorrelation' -as [type]) -or -not ('Ecc.WindowsDiskProcessProbe' -as [type]) -or -not ('Ecc.IDiskTraceSealApi' -as [type])){throw 'Disk trace types were loaded from an older build; fully restart ECC before using native disk capture.'}
    $samplerFailed=$false
}finally{
    if($samplerReport){try{$samplerReport.Invoke('Import.DiskTraceSession',$samplerStart,$samplerFailed)}catch{}}
}
function Initialize-EccDiskTraceSession {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState,[Ecc.IDiskTraceSessionApi]$Backend)
    if($SharedState.DiskTraceSession){throw 'Previous disk trace ownership remains; clean it up before starting another session.'}
    $owner=if($Backend){[Ecc.DiskTraceSession]::new($Backend)}else{[Ecc.DiskTraceSession]::new()}
    $SharedState.DiskTraceSession=$owner # Ownership published before any native start.
    try {
        $started=$owner.TryStart()
        $SharedState['_MetricDiskTraceStatus']=[pscustomobject]@{State=[string]$owner.State;Error=$owner.LastError;Detail=$owner.Detail;CaptureVerified=$false}
        if(-not $started -and $null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[WARN][GUI] '+$owner.Detail)}
        return $owner
    }catch{
        if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[ERROR][GUI] Disk trace initialization failed: '+$_.Exception.Message)}
        throw
    }
}
function Complete-EccDiskTraceSession {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState)
    $owner=$SharedState.DiskTraceSession
    if(-not $owner){return}
    try{
        $owner.Dispose()
        $SharedState['_MetricDiskTraceStatus']=[pscustomobject]@{State=[string]$owner.State;Error=$owner.LastError;Detail=$owner.Detail;CaptureVerified=$false}
        $SharedState.DiskTraceSession=$null
    }catch{
        $SharedState['_MetricDiskTraceStatus']=[pscustomobject]@{State=[string]$owner.State;Error=$owner.LastError;Detail=$owner.Detail;CaptureVerified=$false}
        if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[ERROR][Shutdown] Disk trace cleanup pending: '+$_.Exception.Message)}
        throw # Retain the owner and block completion; retry remains possible.
    }
}
Export-ModuleMember -Function Initialize-EccDiskTraceSession,Complete-EccDiskTraceSession
