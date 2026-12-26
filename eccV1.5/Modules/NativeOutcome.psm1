$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Metadata only. This module never discovers a target or invokes a native/input API.
$script:NativeOutcomeBinding=$null
$script:NativeOutcomeRoles=@{}
function New-EccNativeOutcome {
    param([ValidateSet('stdin','console_signal','console_visibility','borderless_resize')][string]$Role)
    @{Id=[guid]::NewGuid().ToString('N');Role=$Role;Clock=[Diagnostics.Stopwatch]::StartNew();Complete=$false;Receipt=$null;
      Phase='prepare';FailurePhase='none';Outcome='not_attempted';Selection='not_assessed';Candidates=0L;Identity='unverified';
      Visibility='not_called';Focus='not_called';Payload='not_called';Enter='not_called';Signal='not_called';Release='not_called';Message='not_called';
      Stream='not_called';Fallback='none';Stop='not_requested';Ownership='not_assessed'}
}
function Complete-EccNativeOutcome {
    param($Observation,$State)
    if($null -eq $Observation -or $Observation.Complete){return};$Observation.Complete=$true
    try{
        $bound=$null;if($script:NativeOutcomeBinding){$bound=$script:NativeOutcomeBinding.Target}
        if(-not [object]::ReferenceEquals($bound,$State)){$script:NativeOutcomeRoles=@{};$script:NativeOutcomeBinding=if($null -ne $State){[WeakReference]::new($State)}else{$null}}
        if(-not $script:NativeOutcomeRoles.ContainsKey($Observation.Role)){$script:NativeOutcomeRoles[$Observation.Role]=@{Id=[guid]::NewGuid().ToString('N');Calls=0L;Issues=0L;Suppressed=0L;Active=$false;Clock=[Diagnostics.Stopwatch]::StartNew();LastNotice=0L}}
        $owner=$script:NativeOutcomeRoles[$Observation.Role];$owner.Calls++
        $issue=$Observation.Outcome -in @('failed','refused','threw') -or $Observation.Focus -eq 'returned_false' -or $Observation.Signal -eq 'returned_false' -or $Observation.Release -eq 'returned_false' -or $Observation.Candidates -gt 1 -or $Observation.Fallback -eq 'stream_failed'
        $transition='none'
        if($issue){
            $owner.Issues++
            if(-not $owner.Active){$transition='first_issue';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            elseif($owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000){$transition='summary';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            else{$owner.Suppressed++}
            $owner.Active=$true
        }elseif($owner.Active -and $Observation.Outcome -eq 'returned'){$transition='later_call_returned';$owner.Active=$false}
        $row=@{id=$Observation.Id;observerId=$owner.Id;role=$Observation.Role;phase=$Observation.Phase;failurePhase=$Observation.FailurePhase;outcome=$Observation.Outcome;
          selection=$Observation.Selection;candidates=[long]$Observation.Candidates;identity=$Observation.Identity;visibility=$Observation.Visibility;focus=$Observation.Focus;
          payload=$Observation.Payload;enter=$Observation.Enter;signal=$Observation.Signal;release=$Observation.Release;message=$Observation.Message;stream=$Observation.Stream;fallback=$Observation.Fallback;
          stop=$Observation.Stop;ownership=$Observation.Ownership;elapsedMs=$Observation.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o');
          transition=$transition;calls=$owner.Calls;issueAttempts=$owner.Issues;suppressedAttempts=$owner.Suppressed;publication='not_requested';
          foregroundObserved=$false;gameAcknowledged=$false;nativeEffectVerified=$false;nativeError='not_captured_by_declaration'}
        try{if($null -ne $State){
            # No log/REC I/O under this nonblocking, tiny state merge.
            $row.publication='contended'
            if([Threading.Monitor]::TryEnter($State.SyncRoot)){
                try{
                    $latest=@{}
                    foreach($role in @('stdin','console_signal','console_visibility','borderless_resize')){if($State.NativeControlHealth -and $State.NativeControlHealth[$role]){$latest[$role]=$State.NativeControlHealth[$role]}}
                    $prior=$null;if($latest[$Observation.Role]){$prior=$latest[$Observation.Role].Latest}
                    $snapshot=$row.Clone();$snapshot.publication='returned'
                    $latest[$Observation.Role]=@{Latest=$snapshot;Previous=$prior};$State.NativeControlHealth=$latest;$row.publication='returned'
                }finally{[Threading.Monitor]::Exit($State.SyncRoot)}
            }
        }}catch{$row.publication='failed'}
        $Observation.Receipt=$row
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::NativeControlOutcome($row)}}catch{}
        if($transition -ne 'none' -and $null -ne $State){
            $level=if($transition -eq 'later_call_returned'){'INFO'}else{'WARN'}
            try{if($null -ne $State.LogQueue){$State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$level][NativeOutcome] role=$($Observation.Role); transition=$transition; outcome=$($Observation.Outcome); phase=$($Observation.Phase); selection=$($Observation.Selection); candidates=$($Observation.Candidates); priorVisibility=$($Observation.Visibility); focus=$($Observation.Focus); payload/enter=$($Observation.Payload)/$($Observation.Enter); stream=$($Observation.Stream); signal=$($Observation.Signal); release/message=$($Observation.Release)/$($Observation.Message); stop=$($Observation.Stop); publishedOwner=$($Observation.Ownership); suppressedAttempts=$($owner.Suppressed). Role-level call evidence; foreground, game acknowledgement and native effect remain unverified.")}}catch{}
        }
    }catch{} # Evidence cannot replace an existing return, exception or stop decision.
}
Export-ModuleMember -Function New-EccNativeOutcome,Complete-EccNativeOutcome

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.NativeOutcome' $script:eccImportClock $false}
