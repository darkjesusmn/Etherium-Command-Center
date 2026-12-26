$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
$script:ApiOutcomeBinding=$null
$script:ApiOutcomeRoles=@{}
function Get-EccApiMethod {
    param([string]$Method)
    if($Method -and $Method.ToUpperInvariant() -in @('GET','POST','PUT','PATCH','DELETE','HEAD','OPTIONS')){return $Method.ToUpperInvariant()}
    'other'
}
function New-EccApiOutcome {
    param([ValidateSet('palworld','satisfactory','rest_command','api_command')][string]$Role,[string]$Method,[guid]$RequestId=[guid]::Empty,[ValidateRange(1,2)][int]$Attempt=1)
    if($RequestId -eq [guid]::Empty){$RequestId=[guid]::NewGuid()}
    @{Id=$RequestId.ToString('N');Role=$Role;Attempt=$Attempt;Clock=[Diagnostics.Stopwatch]::StartNew();Complete=$false;
      Requested=(Get-EccApiMethod $Method);Effective='unknown';Phase='prepare';FailurePhase='none';Outcome='threw';Preparation='none';Response='not_observed';Schema='not_assessed';FunctionKind='other';Status=$null;Transport='not_attempted';Failure='none';Fallback='none'}
}
function Complete-EccApiOutcome {
    param($Observation,$State)
    if($Observation.Complete){return};$Observation.Complete=$true
    try{
        $bound=$null;if($script:ApiOutcomeBinding){$bound=$script:ApiOutcomeBinding.Target}
        if(-not [object]::ReferenceEquals($bound,$State)){$script:ApiOutcomeRoles=@{};$script:ApiOutcomeBinding=if($null -ne $State){[WeakReference]::new($State)}else{$null}}
        if(-not $script:ApiOutcomeRoles.ContainsKey($Observation.Role)){$script:ApiOutcomeRoles[$Observation.Role]=@{Id=[guid]::NewGuid().ToString('N');Calls=0L;Issues=0L;Suppressed=0L;Active=$false;Clock=[Diagnostics.Stopwatch]::StartNew();LastNotice=0L}}
        $owner=$script:ApiOutcomeRoles[$Observation.Role];$owner.Calls++
        $issue=$Observation.Outcome -in @('failed','threw','refused','alternate_route') -or $Observation.Preparation -in @('serialization_fallback','serialization_failed','raw_fallback','null_fallback','ignored_argument','default_after_parse_failure','default_after_ignored_argument') -or $Observation.Response -in @('malformed','unavailable')
        $transition='none'
        if($issue){
            $owner.Issues++
            if(-not $owner.Active){$transition='first_issue';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            elseif($owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000){$transition='summary';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            else{$owner.Suppressed++}
            $owner.Active=$true
        }elseif($owner.Active -and $Observation.Outcome -in @('returned','prepared')){$transition='later_usable_attempt';$owner.Active=$false}
        $status=$null;if(($Observation.Status -is [int] -or $Observation.Status -is [long]) -and $Observation.Status -ge 100 -and $Observation.Status -le 599){$status=[int]$Observation.Status}
        $row=@{id=$Observation.Id;observerId=$owner.Id;publication='not_requested';role=$Observation.Role;attempt=[long]$Observation.Attempt;requested=$Observation.Requested;effective=$Observation.Effective;phase=$Observation.Phase;failurePhase=$Observation.FailurePhase;
            outcome=$Observation.Outcome;preparation=$Observation.Preparation;response=$Observation.Response;schema=$Observation.Schema;functionKind=$Observation.FunctionKind;status=$status;transport=$Observation.Transport;failure=$Observation.Failure;fallback=$Observation.Fallback;
            elapsedMs=$Observation.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o');transition=$transition;calls=$owner.Calls;issueAttempts=$owner.Issues;suppressedAttempts=$owner.Suppressed}
        if($null -ne $State){
            # Best-effort metadata never waits behind another state owner.
            # The tiny atomic merge prevents different role publications from
            # erasing each other; no I/O or logging occurs under this gate.
            $row.publication='contended'
            if([Threading.Monitor]::TryEnter($State.SyncRoot)){
                try{
                    $latest=@{}
                    foreach($role in @('palworld','satisfactory','rest_command','api_command')){if($State.ApiRequestHealth -and $State.ApiRequestHealth[$role]){$latest[$role]=$State.ApiRequestHealth[$role]}}
                    $prior=$null;if($latest[$Observation.Role]){$prior=$latest[$Observation.Role].Latest}
                    $snapshot=$row.Clone();$snapshot.publication='returned'
                    $latest[$Observation.Role]=@{Latest=$snapshot;Previous=$prior};$State.ApiRequestHealth=$latest
                    $row.publication='returned'
                }finally{[Threading.Monitor]::Exit($State.SyncRoot)}
            }
        }
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::ApiRequestOutcome($row)}}catch{}
        if($transition -ne 'none' -and $null -ne $State){
            $level=if($transition -eq 'later_usable_attempt'){'INFO'}else{'WARN'}
            try{if($null -ne $State.LogQueue){$State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$level][ApiOutcome] role=$($Observation.Role); transition=$transition; outcome=$($Observation.Outcome); phase=$($Observation.Phase); HTTP=$($Observation.Status); parse=$($Observation.Response); suppressedAttempts=$($owner.Suppressed). These are role-level observations, not target recovery or verified game actions.")}}catch{}
        }
    }catch{} # Observation cannot replace an API result, failure or retry decision.
}
Export-ModuleMember -Function Get-EccApiMethod,New-EccApiOutcome,Complete-EccApiOutcome

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ApiOutcome' $script:eccImportClock $false}
