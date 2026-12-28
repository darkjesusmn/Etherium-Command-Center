# Offline analysis of REC span pairs. Residual windows are not exclusive CPU time.
Import-Module (Join-Path $PSScriptRoot DiagnosticGapContext.psm1)
function Get-UiSpanId($value){$id=0L;if([long]::TryParse([string]$value,[ref]$id) -and $id -gt 0){return $id.ToString([Globalization.CultureInfo]::InvariantCulture)};return $null}
function Get-UiSpanTime($value){
    $at=[datetimeoffset]::MinValue
    if([string]$value -notmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$' -or -not [datetimeoffset]::TryParse([string]$value,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$at)){return $null}
    return $at.UtcDateTime
}
function Get-UiSpanUnion($intervals){
    $total=0L;$start=$null;$end=$null
    foreach($interval in @($intervals|Sort-Object Start,End)){
        if($null -eq $start){$start=$interval.Start;$end=$interval.End}
        elseif($interval.Start -le $end){$end=[math]::Max([long]$end,[long]$interval.End)}
        else{$total+=($end-$start);$start=$interval.Start;$end=$interval.End}
    }
    if($null -ne $start){$total+=($end-$start)};return $total/10000.0
}
function Get-EccReportUiSpanContext {
    param([Collections.IDictionary]$Starts,[Collections.IDictionary]$Ends,[object[]]$UiThreads,[object[]]$Gaps,[string]$ParentRequest='')
$operatorTraceFile=Join-Path $PSScriptRoot OperatorTrace.ps1
$operatorAction='Match interface work to recorded gaps'
$operatorClock=$null
$operatorFailure=$null
if(Test-Path -LiteralPath $operatorTraceFile){
    . $operatorTraceFile
    $operatorClock=Start-EccOperatorLog $operatorAction $ParentRequest
    Write-EccOperatorLog $operatorAction DEBUG "stage=join-spans gaps=$($Gaps.Count) threads=$($UiThreads.Count)"
}
try {
    $knownUi=[Collections.Generic.HashSet[string]]::new()
    foreach($value in $UiThreads){$id=Get-UiSpanId $value;if($id){[void]$knownUi.Add($id)}}
    $rows=[Collections.Generic.List[object]]::new();$nodes=@{};$otherThreads=0;$unknownThreads=0;$missingStarts=0
    foreach($key in @($Ends.Keys|Sort-Object)){
        $finish=$Ends[$key];$id=Get-UiSpanId $finish.id
        if(-not $Starts.Contains($key)){$missingStarts++;continue}
        $begin=$Starts[$key];$firstThread=Get-UiSpanId $begin.threadId;$lastThread=Get-UiSpanId $finish.threadId
        if(-not $knownUi.Count -or -not $firstThread -or -not $lastThread){$unknownThreads++;continue}
        if($firstThread -ne $lastThread){$unknownThreads++;continue}
        if(-not $knownUi.Contains($firstThread)){$otherThreads++;continue}
        $start=Get-UiSpanTime $begin.atUtc;$end=Get-UiSpanTime $finish.atUtc
        $duration=$null
        if($finish.elapsedMs -is [ValueType] -and $finish.elapsedMs -isnot [bool]){try{$number=[double]$finish.elapsedMs;if(-not [double]::IsNaN($number) -and -not [double]::IsInfinity($number) -and $number -ge 0){$duration=$number}}catch{}}
        $window=if($null -ne $start -and $null -ne $end -and $end -ge $start){($end.Ticks-$start.Ticks)/10000.0}else{$null}
        $status=if(-not $id -or (Get-UiSpanId $begin.id) -ne $id -or [string]$begin.name -cne [string]$finish.name){'Span identity mismatch'}elseif($null -eq $window -or $null -eq $duration){'Timing unavailable'}elseif([math]::Abs($window-$duration) -gt 50){'Clock alignment uncertain'}else{'Usable timestamp window'}
        $parent=Get-UiSpanId $begin.parentId;$endParent=Get-UiSpanId $finish.parentId
        $parentStatus=if((-not [string]::IsNullOrEmpty([string]$begin.parentId) -and -not $parent) -or (-not [string]::IsNullOrEmpty([string]$finish.parentId) -and -not $endParent)){'Invalid parent metadata'}elseif($parent -ne $endParent){'Conflicting parent metadata'}elseif(-not $parent){'No parent recorded'}else{'Parent not captured on UI thread'}
        $name=if($finish.name -is [string]){$finish.name}else{$null};$source=if($finish.location -is [string]){$finish.location}else{$null}
        $row=[pscustomobject]@{SpanRecord=($rows.Count+1);SpanId=$id;ParentId=$parent;ThreadId=$firstThread;Name=$name;Source=$source;StartedUtc=$(if($null -ne $start){$start.ToString('o')}else{$null});EndedUtc=$(if($null -ne $end){$end.ToString('o')}else{$null});RecordedElapsedMs=$duration;TimestampWindowMs=$window;TimingStatus=$status;ParentLink=$parentStatus;CapturedDirectChildren=0;CapturedChildUnionMs=$null;WindowOutsideCapturedChildrenMs=$null}
        $rows.Add($row)
        if($id){$nodes[$id]=@{Row=$row;Start=$(if($null -ne $start){$start.Ticks}else{$null});End=$(if($null -ne $end){$end.Ticks}else{$null});Children=[Collections.Generic.List[object]]::new()}}
    }
    foreach($node in $nodes.Values){
        $row=$node.Row
        if($row.ParentLink -in @('Invalid parent metadata','Conflicting parent metadata','No parent recorded') -or -not $nodes.ContainsKey($row.ParentId)){continue}
        $seen=[Collections.Generic.HashSet[string]]::new();[void]$seen.Add($row.SpanId);$ancestor=$row.ParentId;$cycle=$false
        while($ancestor -and $nodes.ContainsKey($ancestor)){
            if(-not $seen.Add($ancestor)){$cycle=$true;break}
            $ancestor=$nodes[$ancestor].Row.ParentId
        }
        if($cycle){$row.ParentLink='Cyclic parent metadata';continue}
        $parent=$nodes[$row.ParentId]
        if($parent.Row.ThreadId -ne $row.ThreadId){$row.ParentLink='Parent belongs to another UI thread';continue}
        if($row.TimingStatus -ne 'Usable timestamp window' -or $parent.Row.TimingStatus -ne 'Usable timestamp window'){$row.ParentLink='Parent/child timing unavailable';continue}
        if($node.Start -lt $parent.Start -or $node.End -gt $parent.End){$row.ParentLink='Child outside parent timestamp window';continue}
        $row.ParentLink='Captured UI parent';$parent.Children.Add([pscustomobject]@{Start=$node.Start;End=$node.End})
    }
    $projectedByThread=@{};$recordsByThread=@{}
    foreach($row in $rows){
        if($row.TimingStatus -ne 'Usable timestamp window'){continue}
        $node=$nodes[$row.SpanId];$union=Get-UiSpanUnion $node.Children
        $row.CapturedDirectChildren=$node.Children.Count;$row.CapturedChildUnionMs=[math]::Round($union,3);$row.WindowOutsideCapturedChildrenMs=[math]::Round([math]::Max([double]0,[double]($row.TimestampWindowMs-$union)),3)
        if(-not $projectedByThread.ContainsKey($row.ThreadId)){$projectedByThread[$row.ThreadId]=[Collections.Generic.List[object]]::new();$recordsByThread[$row.ThreadId]=[Collections.Generic.List[object]]::new()}
        $projectedByThread[$row.ThreadId].Add([pscustomobject]@{AtUtc=$row.EndedUtc;ElapsedMs=$row.TimestampWindowMs;Failed=$null;PhaseMeasured=$false;PhaseAccountingValid=$false})
        $recordsByThread[$row.ThreadId].Add($row)
    }
    $context=[Collections.Generic.List[object]]::new();$gapBuckets=@{};$gapNumbers=@{};$links=[Collections.Generic.List[object]]::new()
    for($i=0;$i -lt $Gaps.Count;$i++){
        $gap=$Gaps[$i];$thread=Get-UiSpanId $gap.ThreadId;$known=$thread -and $knownUi.Contains($thread)
        $context.Add([pscustomobject]@{GapRecord=($i+1);GapThreadId=$thread;AtUtc=$gap.AtUtc;GapMs=$gap.GapMs;UiThreadIdentityAvailable=[bool]$known;IntervalAvailable=$null;CapturedUiSpanIntersections=$null;EstimatedCapturedUiSpanUnionMs=$null;GapWindowOutsideCapturedUiSpansMs=$null})
        if($known){if(-not $gapBuckets.ContainsKey($thread)){$gapBuckets[$thread]=[Collections.Generic.List[object]]::new();$gapNumbers[$thread]=[Collections.Generic.List[int]]::new()};$gapBuckets[$thread].Add($gap);$gapNumbers[$thread].Add($i)}
    }
    foreach($thread in $gapBuckets.Keys){
        $passes=if($projectedByThread.ContainsKey($thread)){$projectedByThread[$thread].ToArray()}else{@()}
        $joined=Get-EccReportGapContext -Gaps $gapBuckets[$thread].ToArray() -GapResources @() -Delivery $passes -Samples @() -ParentRequest $script:operatorRequest
        foreach($gap in $joined.Rows){
            $row=$context[$gapNumbers[$thread][$gap.GapRecord-1]];$row.IntervalAvailable=$gap.IntervalAvailable
            if($gap.IntervalAvailable){$row.CapturedUiSpanIntersections=$gap.EstimatedDeliveryPasses;$row.EstimatedCapturedUiSpanUnionMs=$gap.EstimatedDeliveryUnionMs;$row.GapWindowOutsideCapturedUiSpansMs=[math]::Round([math]::Max([double]0,[double]($gap.GapMs-$gap.EstimatedDeliveryUnionMs)),3)}
        }
        foreach($link in $joined.Links){$span=$recordsByThread[$thread][$link.DeliveryRecord-1];$links.Add([pscustomobject]@{GapRecord=($gapNumbers[$thread][$link.GapRecord-1]+1);SpanRecord=$span.SpanRecord;SpanId=$span.SpanId;ParentId=$span.ParentId;Name=$span.Name;Source=$span.Source;EstimatedOverlapMs=$link.EstimatedOverlapMs;WholeSpanWindowMs=$span.TimestampWindowMs;WholeWindowOutsideCapturedChildrenMs=$span.WindowOutsideCapturedChildrenMs})}
    }
    if($operatorClock){Write-EccOperatorLog $operatorAction CONTEXT "Matched $($links.Count) UI intersections. Unknown thread pairs=$unknownThreads missing starts=$missingStarts."}
    [pscustomobject]@{Spans=$rows.ToArray();Links=$links.ToArray();Gaps=$context.ToArray();KnownUiThreadIds=@($knownUi);PairsWithUnknownThread=$unknownThreads;OtherThreadPairs=$otherThreads;EndsWithoutStart=$missingStarts;UnusableUiTimingPairs=@($rows|Where-Object TimingStatus -ne 'Usable timestamp window').Count}
} catch {
    $operatorFailure=$_
    throw
} finally {
    if($operatorClock){Stop-EccOperatorLog $operatorAction $operatorClock $operatorFailure}
}
}
Export-ModuleMember -Function Get-EccReportUiSpanContext
