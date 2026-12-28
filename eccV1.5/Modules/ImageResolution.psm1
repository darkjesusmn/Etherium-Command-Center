# Scalar accounting only. Never stores a model, manifest, entry, key or path.
$script:ImageResolutionOwners=@{}
function New-EccImageResolution {
    param([ValidateSet('archive_mc','archive_hy','catalog_mc','catalog_hy','catalog_pz','preview_mc','preview_hy','preview_pz','preview_vehicle','preview_other')][string]$Role)
    $counts=@{}
    foreach($name in @('json_read','json_ok','json_empty','json_oversized','json_invalid','json_unreadable','manifest_missing','manifest_valid','manifest_schema_missing','manifest_invalid','manifest_unreadable','models','direct','inherited','model_fallback','unresolved','parent_missing','parent_cycle','parent_depth','reference_missing','reference_cycle','reference_depth','optional_absent','lookup_direct','lookup_fallback','lookup_miss','lookup_failed','copy_attempted','copy_returned','copy_failed','retained_fallback','cancelled')){$counts[$name]=0L}
    @{Id=[guid]::NewGuid().ToString('N');Role=$Role;Clock=[Diagnostics.Stopwatch]::StartNew();Counts=$counts;Outcome='returned';Result='not_assessed';Receipt=$null;Complete=$false}
}
function Add-EccImageResolution {
    param($Scope,[string]$Counter,[long]$Count=1)
    try{if($Scope -and $Count -ge 0 -and $Scope.Counts.ContainsKey($Counter)){$Scope.Counts[$Counter]+=$Count}}catch{}
}
function Set-EccImageResolutionFailure {
    param($Scope,$Failure)
    try{
        if($Failure.Exception.GetBaseException() -is [OperationCanceledException]){$Scope.Outcome='cancelled';Add-EccImageResolution $Scope cancelled}
        else{$Scope.Outcome='failed'}
    }catch{}
}
function Complete-EccImageResolution {
    param($Scope,$State)
    if(-not $Scope -or $Scope.Complete){return};$Scope.Complete=$true
    try{
        if(-not $script:ImageResolutionOwners.ContainsKey($Scope.Role)){$script:ImageResolutionOwners[$Scope.Role]=@{Id=[guid]::NewGuid().ToString('N');Calls=0L;Issues=0L;Suppressed=0L;Active=$false;Clock=[Diagnostics.Stopwatch]::StartNew();LastNotice=0L;NoticeSeen=$false}}
        $owner=$script:ImageResolutionOwners[$Scope.Role];$owner.Calls++
        $issue=$Scope.Outcome -eq 'failed'
        foreach($key in @('json_oversized','json_invalid','json_unreadable','manifest_invalid','manifest_unreadable','parent_cycle','parent_depth','reference_cycle','reference_depth','copy_failed','lookup_failed')){if($Scope.Counts[$key] -gt 0){$issue=$true}}
        $notice='none';$normalNotice=$false
        if($issue){
            $owner.Issues++
            if(-not $owner.NoticeSeen){$notice='first_issue';$normalNotice=$true}
            elseif($owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000){$notice='summary';$normalNotice=$true}
            else{$owner.Suppressed++}
            $owner.Active=$true
        }elseif($owner.Active -and $Scope.Outcome -eq 'returned'){$notice='later_return';$owner.Active=$false}
        if($normalNotice){$owner.LastNotice=$owner.Clock.ElapsedMilliseconds;$owner.NoticeSeen=$true}
        if($Scope.Outcome -ne 'returned'){$Scope.Result='not_assessed'}
        $classicStart=[Diagnostics.Stopwatch]::GetTimestamp()
        $classicOutcome='failed'
        try{
            $row=@{id=$Scope.Id;observerId=$owner.Id;role=$Scope.Role;outcome=$Scope.Outcome;result=$Scope.Result;notice=$notice;normalNotice=$normalNotice;calls=$owner.Calls;issueScopes=$owner.Issues;suppressedScopes=$owner.Suppressed;
                elapsedMs=$Scope.Clock.Elapsed.TotalMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o');sourceCoverageVerified=$false;previewDecodeVerified=$false}
            foreach($entry in $Scope.Counts.GetEnumerator()){$row[$entry.Key]=[long]$entry.Value}
            $Scope.Receipt=$row
            $classicOutcome='completed'
        }finally{
            try{
                $classicSink=[AppDomain]::CurrentDomain.GetData('Ecc.ClassicOperation')
                if($classicSink){$classicSink.Invoke('ImageResolution.psm1','Summarize image lookup counters for the resolution receipt','ECC could not assemble the image lookup receipt. Check the resolution counters and repeat the lookup before relying on its statistics.',$classicStart,$classicOutcome)}
            }catch{}
        }
        try{if($State){
            $latest=@{};foreach($role in @('archive_mc','archive_hy')){if($State.ImageResolutionEvidence -and $State.ImageResolutionEvidence[$role]){$latest[$role]=$State.ImageResolutionEvidence[$role]}}
            $prior=$null;if($latest[$Scope.Role]){$prior=$latest[$Scope.Role].Latest}
            $latest[$Scope.Role]=@{Latest=$row.Clone();Previous=$prior};$State.ImageResolutionEvidence=$latest
        }}catch{}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::ImageResolutionOutcome($row)}}catch{}
    }catch{} # Evidence never changes mapping/fallback/cancellation policy.
}
Export-ModuleMember -Function New-EccImageResolution,Add-EccImageResolution,Set-EccImageResolutionFailure,Complete-EccImageResolution
