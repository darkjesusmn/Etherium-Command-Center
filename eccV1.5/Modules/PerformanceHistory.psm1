$samplerReport=[AppDomain]::CurrentDomain.GetData('Ecc.SamplerReport')
$samplerStart=[Diagnostics.Stopwatch]::GetTimestamp()
$samplerFailed=$true
try{
if(-not ('Ecc.PerformanceHistory' -as [type])){Add-Type -LiteralPath @((Join-Path $PSScriptRoot PerformanceHistory.cs),(Join-Path $PSScriptRoot PerformanceGraph.cs)) -ReferencedAssemblies System.Core,System.Drawing,System.Windows.Forms}
if(-not ('Ecc.PerformanceGraph' -as [type])){throw 'Performance graph assembly changed. Fully restart ECC before loading this build.'}
    $samplerFailed=$false
}finally{
    if($samplerReport){try{$samplerReport.Invoke('Import.PerformanceHistory',$samplerStart,$samplerFailed)}catch{}}
}

function Initialize-EccPerformanceHistory {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState,[ValidateSet(500,1000,2000)][int]$SampleIntervalMilliseconds=2000)
    $capacity=[Math]::Max(1024,[int][Math]::Ceiling(1800000.0/$SampleIntervalMilliseconds)+1)
    if($SharedState.PerformanceHistory -and $SharedState.PerformanceHistory -isnot [Ecc.PerformanceHistory]){throw 'Unexpected performance history state.'}
    if($SharedState.PerformanceHistory -and $SharedState.PerformanceHistory.Capacity -lt $capacity){throw 'Existing performance history is too small for the requested sampling interval. Fully restart ECC before changing sampling cadence.'}
    if(-not $SharedState.PerformanceHistory){$SharedState.PerformanceHistory=[Ecc.PerformanceHistory]::new($capacity,1800,65)}
    return $SharedState.PerformanceHistory
}
function Get-EccPerformanceWindow {
    param([Parameter(Mandatory=$true)][hashtable]$SharedState,[string]$Timeline='overall',[Parameter(Mandatory=$true)][string]$Metric,
        [ValidateSet(10,30)][int]$Minutes=10,[ValidateRange(1,2048)][int]$PointBudget=120,[double]$GapSeconds=6,
        [double]$NowSeconds=[Ecc.PerformanceHistory]::NowSeconds)
    if(-not $SharedState.PerformanceHistory){throw 'Performance history is not initialized.'}
    $SharedState.PerformanceHistory.Query($Timeline,$Metric,$NowSeconds,$Minutes*60,$PointBudget,$GapSeconds)
}
# The receipt is optional and belongs to the existing producer call. Older
# stores/test adapters keep their two-argument contract and unknown reasons.
# Capture is fenced separately so evidence failure cannot replace/replay work.
$script:HistoryAdmissionSupported=$null -ne [Ecc.PerformanceHistory].GetMethod('CreateAppendObservation')
function Invoke-EccHistoryAppend {
    param($History,[string]$Timeline,$Sample,[ref]$Admission)
    $receipt=$null
    try{if($script:HistoryAdmissionSupported -and $History -is [Ecc.PerformanceHistory]){$receipt=$History.CreateAppendObservation()}}catch{}
    try{
        if($null -ne $receipt){return $History.TryAppendObserved($Timeline,$Sample,$receipt)}
        return $History.TryAppend($Timeline,$Sample)
    }finally{
        try{$Admission.Value=if($null -ne $receipt){$receipt.Capture()}else{@{status='unsupported'}}}catch{}
    }
}
Export-ModuleMember -Function Initialize-EccPerformanceHistory,Get-EccPerformanceWindow,Invoke-EccHistoryAppend
