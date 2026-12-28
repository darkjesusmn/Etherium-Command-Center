# Offline joins over the reader's validated metadata projections. No ECC actions.
function Get-ContextTicks($value){
    if(-not $value){return $null}
    $parsed=[datetimeoffset]::MinValue
    if([string]$value -notmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$' -or -not [datetimeoffset]::TryParse([string]$value,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$parsed)){return $null}
    return $parsed.UtcDateTime.Ticks
}
function Get-ContextInterval($at,$duration,$row,[int]$record){
    $end=Get-ContextTicks $at
    if($null -eq $end -or $null -eq $duration -or $duration -isnot [ValueType] -or $duration -is [bool]){return $null}
    try{$width=[double]$duration*10000.0}catch{return $null}
    if([double]::IsNaN($width) -or [double]::IsInfinity($width) -or $width -lt 0 -or $width -gt $end){return $null}
    $ticks=[long][math]::Round($width)
    if($ticks -gt $end){return $null}
    return [pscustomobject]@{Start=([long]$end-$ticks);End=[long]$end;Row=$row;Record=$record}
}
function Find-ContextSample([long[]]$Ticks,[long]$Target,[bool]$After){
    $low=0;$high=$Ticks.Count-1;$found=-1
    while($low -le $high){
        $middle=$low+[int][math]::Floor(($high-$low)/2)
        if($After){if($Ticks[$middle] -ge $Target){$found=$middle;$high=$middle-1}else{$low=$middle+1}}
        else{if($Ticks[$middle] -le $Target){$found=$middle;$low=$middle+1}else{$high=$middle-1}}
    }
    return $found
}
function Get-EccReportGapContext {
    param([object[]]$Gaps,[object[]]$GapResources,[object[]]$Delivery,[object[]]$Samples,[string]$ParentRequest='')
$operatorTraceFile=Join-Path $PSScriptRoot OperatorTrace.ps1
$operatorAction='Match gaps to resource and delivery samples'
$operatorClock=$null
$operatorFailure=$null
if(Test-Path -LiteralPath $operatorTraceFile){
    . $operatorTraceFile
    $operatorClock=Start-EccOperatorLog $operatorAction $ParentRequest
    Write-EccOperatorLog $operatorAction DEBUG "stage=join-gaps gaps=$($Gaps.Count) delivery=$($Delivery.Count) samples=$($Samples.Count)"
}
try {
    $gapIntervals=[Collections.Generic.List[object]]::new();$deliveryIntervals=[Collections.Generic.List[object]]::new();$sampleTimes=[Collections.Generic.List[object]]::new()
    $contexts=[Collections.Generic.List[object]]::new();$links=[Collections.Generic.List[object]]::new()
    $unavailableGaps=0;$unavailableDelivery=0;$unavailableSamples=0
    $resourceFields=@('privateBytes','managedHeapBytes','handles','logQueue','gameLogQueue','diagnosticQueue','droppedDiagnosticEvents')
    for($i=0;$i -lt $Gaps.Count;$i++){
        $gap=$Gaps[$i];$cpu=if($i -lt $GapResources.Count){$GapResources[$i]}else{$null}
        $row=[ordered]@{GapRecord=($i+1);AtUtc=$gap.AtUtc;GapMs=$gap.GapMs;WindowVisible=$gap.WindowVisible;WindowOpacity=$gap.WindowOpacity;IntervalAvailable=$false;EstimatedDeliveryPasses=$null;EstimatedDeliveryUnionMs=$null;CandidateDeliveryRecord=$null;CandidateWholePassMs=$null;CandidateLargestMeasuredStage=$null;CandidateWholeStageMs=$null;PreviousSampleRecord=$null;PreviousSampleAtUtc=$null;PreviousSampleAgeMs=$null;NextSampleRecord=$null;NextSampleAtUtc=$null;NextSampleDelayMs=$null;ResourceSamplesInWindow=$null;UiCpuContextValid=$cpu.UiCpuContextValid;ObservedUiThreadCpuMs=$cpu.ObservedUiThreadCpuMs;UiThreadCpuIntervalMs=$cpu.uiThreadCpuIntervalMs;Gen0Collections=$cpu.gen0Collections;Gen1Collections=$cpu.gen1Collections;Gen2Collections=$cpu.gen2Collections}
        foreach($prefix in @('Previous_','Next_')){foreach($field in $resourceFields){$row[$prefix+$field]=$null}}
        $context=[pscustomobject]$row;$contexts.Add($context)
        $interval=Get-ContextInterval $gap.AtUtc $gap.GapMs $context ($i+1)
        if($interval){$context.IntervalAvailable=$true;$gapIntervals.Add($interval)}else{$unavailableGaps++}
    }
    for($i=0;$i -lt $Delivery.Count;$i++){
        $interval=Get-ContextInterval $Delivery[$i].AtUtc $Delivery[$i].ElapsedMs $Delivery[$i] ($i+1)
        if($interval){$deliveryIntervals.Add($interval)}else{$unavailableDelivery++}
    }
    for($i=0;$i -lt $Samples.Count;$i++){
        $ticks=Get-ContextTicks $Samples[$i].AtUtc
        if($null -ne $ticks){$sampleTimes.Add([pscustomobject]@{At=$ticks;Row=$Samples[$i];Record=($i+1)})}else{$unavailableSamples++}
    }
    $orderedGaps=@($gapIntervals|Sort-Object Start,End,Record)
    $orderedDelivery=@($deliveryIntervals|Sort-Object Start,End,Record)
    $orderedSamples=@($sampleTimes|Sort-Object At,Record)
    [long[]]$sampleTicks=@($orderedSamples|ForEach-Object At)
    $active=[Collections.Generic.List[object]]::new();$cursor=0
    $stageFields=@('parserUiMs','shutdownMs','programJournalMs','programDisplayMs','gameIngressMs','gameDisplayMs','otherMs')
    foreach($gap in $orderedGaps){
        $context=$gap.Row
        for($i=$active.Count-1;$i -ge 0;$i--){if($active[$i].End -le $gap.Start){$active.RemoveAt($i)}}
        while($cursor -lt $orderedDelivery.Count -and $orderedDelivery[$cursor].Start -lt $gap.End){
            $pass=$orderedDelivery[$cursor];if($pass.End -gt $gap.Start){$active.Add($pass)};$cursor++
        }
        $overlaps=[Collections.Generic.List[object]]::new()
        foreach($pass in $active){
            $start=[math]::Max([long]$pass.Start,[long]$gap.Start);$end=[math]::Min([long]$pass.End,[long]$gap.End)
            if($end -le $start){continue}
            $overlap=($end-$start)/10000.0
            $overlaps.Add([pscustomobject]@{Start=$start;End=$end;Pass=$pass;Overlap=$overlap})
            $links.Add([pscustomobject]@{GapRecord=$gap.Record;DeliveryRecord=$pass.Record;DeliveryAtUtc=$pass.Row.AtUtc;WholePassMs=$pass.Row.ElapsedMs;EstimatedOverlapMs=[math]::Round($overlap,3);Failed=$pass.Row.Failed;PhaseMeasured=$pass.Row.PhaseMeasured;PhaseAccountingValid=$pass.Row.PhaseAccountingValid})
        }
        # Merge clipped intervals: duplicates/overlaps must not double-count time.
        $merged=0L;$left=$null;$right=$null
        foreach($segment in @($overlaps|Sort-Object Start,End)){
            if($null -eq $left){$left=$segment.Start;$right=$segment.End}
            elseif($segment.Start -le $right){$right=[math]::Max([long]$right,[long]$segment.End)}
            else{$merged+=($right-$left);$left=$segment.Start;$right=$segment.End}
        }
        if($null -ne $left){$merged+=($right-$left)}
        $context.EstimatedDeliveryPasses=$overlaps.Count;$context.EstimatedDeliveryUnionMs=[math]::Round($merged/10000.0,3)
        if($overlaps.Count){
            $candidate=@($overlaps|Sort-Object @{Expression='Overlap';Descending=$true},@{Expression={$_.Pass.Record};Descending=$false}|Select-Object -First 1)[0].Pass
            $context.CandidateDeliveryRecord=$candidate.Record;$context.CandidateWholePassMs=$candidate.Row.ElapsedMs
            if($candidate.Row.PhaseAccountingValid -eq $true){
                $value=$candidate.Row;$stage=@($stageFields|Sort-Object {$value.$_} -Descending|Select-Object -First 1)[0]
                $context.CandidateLargestMeasuredStage=$stage;$context.CandidateWholeStageMs=$value.$stage
            }
        }
        $before=Find-ContextSample $sampleTicks $gap.Start $false;$after=Find-ContextSample $sampleTicks $gap.End $true
        if($before -ge 0){$sample=$orderedSamples[$before];$context.PreviousSampleRecord=$sample.Record;$context.PreviousSampleAtUtc=$sample.Row.AtUtc;$context.PreviousSampleAgeMs=[math]::Round(($gap.Start-$sample.At)/10000.0,3);foreach($field in $resourceFields){$context.('Previous_'+$field)=$sample.Row.$field}}
        if($after -ge 0){$sample=$orderedSamples[$after];$context.NextSampleRecord=$sample.Record;$context.NextSampleAtUtc=$sample.Row.AtUtc;$context.NextSampleDelayMs=[math]::Round(($sample.At-$gap.End)/10000.0,3);foreach($field in $resourceFields){$context.('Next_'+$field)=$sample.Row.$field}}
        $first=Find-ContextSample $sampleTicks $gap.Start $true;$last=Find-ContextSample $sampleTicks $gap.End $false
        $context.ResourceSamplesInWindow=if($first -ge 0 -and $last -ge $first){$last-$first+1}else{0}
    }
    if($operatorClock){Write-EccOperatorLog $operatorAction CONTEXT "Matched $($links.Count) delivery intersections. Unavailable intervals: gaps=$unavailableGaps delivery=$unavailableDelivery samples=$unavailableSamples."}
    [pscustomobject]@{Rows=$contexts.ToArray();Links=$links.ToArray();UnavailableGapIntervals=$unavailableGaps;UnavailableDeliveryIntervals=$unavailableDelivery;UnavailableSampleTimes=$unavailableSamples}
} catch {
    $operatorFailure=$_
    throw
} finally {
    if($operatorClock){Stop-EccOperatorLog $operatorAction $operatorClock $operatorFailure}
}
}
Export-ModuleMember -Function Get-EccReportGapContext
