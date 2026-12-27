$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Metadata only; no process/network/config probes or lifecycle operations.
$script:DiscoveryOwners=@{}
function New-EccServerDiscovery {
    param([ValidateSet('ports','live','sync','status','monitor')][string]$Role)
    $counts=@{}
    foreach($name in @('config_failed','native_queries','native_failed','native_unavailable','fallback_calls','fallback_failed','fallback_nonzero','fallback_status_unknown','fallback_lines','owners','ambiguous_owners','process_reads','process_failed','expected_missing','enumerations','enumeration_failed','identity_reads','identity_failed','identity_empty','candidates','generic_excluded','claimed_excluded','weak_excluded','conflict_excluded','multiple_candidates','profiles','accepted','retained_uncertain','removed_entries')){$counts[$name]=0L}
    @{Id=[guid]::NewGuid().ToString('N');Role=$Role;Clock=[Diagnostics.Stopwatch]::StartNew();Counts=$counts;Phase='prepare';Outcome='returned';Decision='not_assessed';Uncertain=$false;Tcp='not_requested';Udp='not_requested';Fallback='not_requested';FallbackExit=$null;Complete=$false;Receipt=$null}
}
function Add-EccServerDiscovery {
    param($Scope,[string]$Counter,[long]$Count=1,[switch]$Uncertain)
    try{if($Scope){if($Count -ge 0 -and $Scope.Counts.ContainsKey($Counter)){$Scope.Counts[$Counter]+=$Count};if($Uncertain){$Scope.Uncertain=$true}}}catch{}
}
function Test-EccExpectedProcessMiss {
    param($Failure)
    # Only a cmdlet's authored ObjectNotFound identity establishes an expected
    # lookup miss. Raw/localized exception text never establishes absence.
    try{return ($Failure.CategoryInfo.Category -eq [Management.Automation.ErrorCategory]::ObjectNotFound -and $Failure.FullyQualifiedErrorId -match '^NoProcessFoundForGiven(?:Id|Name)(?:,|$)')}catch{return $false}
}
function Complete-EccServerDiscovery {
    param($Scope,$State,$Result,[string]$Prefix='')
    if(-not $Scope -or $Scope.Complete){return};$Scope.Complete=$true
    try{
        if(-not $script:DiscoveryOwners.ContainsKey($Scope.Role)){$script:DiscoveryOwners[$Scope.Role]=@{Id=[guid]::NewGuid().ToString('N');Calls=0L;Issues=0L;Suppressed=0L;Seen=$false;PriorIssue=$false;LastNotice=0L;Clock=[Diagnostics.Stopwatch]::StartNew()}}
        $owner=$script:DiscoveryOwners[$Scope.Role];$owner.Calls++
        $issue=$Scope.Uncertain -or $Scope.Outcome -eq 'failed' -or $Scope.Counts.native_failed -gt 0 -or $Scope.Counts.fallback_nonzero -gt 0 -or $Scope.Counts.identity_failed -gt 0
        $notice='none';$normal=$false
        if($issue){$owner.Issues++;if(-not $owner.Seen){$notice='first_issue'}elseif($owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000){$notice='summary'}else{$owner.Suppressed++}}
        elseif($owner.PriorIssue){$notice='later_return'}
        if($notice -in @('first_issue','summary') -or ($notice -eq 'later_return' -and $owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000)){$normal=$true;$owner.Seen=$true;$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
        $owner.PriorIssue=[bool]$issue
        $row=@{id=$Scope.Id;observerId=$owner.Id;role=$Scope.Role;phase=$Scope.Phase;outcome=$Scope.Outcome;decision=$Scope.Decision;uncertain=[bool]$Scope.Uncertain;tcp=$Scope.Tcp;udp=$Scope.Udp;fallback=$Scope.Fallback;fallbackExit=$Scope.FallbackExit;notice=$notice;normalNotice=$normal;calls=$owner.Calls;issueScopes=$owner.Issues;suppressedScopes=$owner.Suppressed;
            elapsedMs=$Scope.Clock.Elapsed.TotalMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o');independentExitVerified=$false;identityRevalidated=$false}
        foreach($entry in $Scope.Counts.GetEnumerator()){$row[$entry.Key]=[long]$entry.Value}
        $Scope.Receipt=$row
        try{if($State -and [Threading.Monitor]::TryEnter($State.SyncRoot)){
            try{
                if(-not $State.ServerDiscoveryHealth){$State.ServerDiscoveryHealth=@{}}
                $prior=$null;if($State.ServerDiscoveryHealth[$Scope.Role]){$prior=$State.ServerDiscoveryHealth[$Scope.Role].Latest}
                $State.ServerDiscoveryHealth[$Scope.Role]=@{Latest=$row.Clone();Previous=$prior}
                if($Scope.Role -eq 'status' -and $Prefix){if(-not $State.ServerDiscoveryStatus){$State.ServerDiscoveryStatus=@{}};$State.ServerDiscoveryStatus[$Prefix.ToUpperInvariant()]=$row.Clone()}
            }finally{[Threading.Monitor]::Exit($State.SyncRoot)}
        }}catch{}
        if($null -ne $Result -and $Result -is [Collections.IDictionary]){
            $Result['DiscoveryEvidence']=$row;$Result['RunningKnown']=(-not $Scope.Uncertain);$Result['IndependentExitVerified']=$false
        }
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::ServerDiscoveryOutcome($row)}}catch{}
    }catch{} # Observability cannot authorize an action or replay a probe.
}
Export-ModuleMember -Function New-EccServerDiscovery,Add-EccServerDiscovery,Test-EccExpectedProcessMiss,Complete-EccServerDiscovery

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ServerDiscovery' $script:eccImportClock $false}
