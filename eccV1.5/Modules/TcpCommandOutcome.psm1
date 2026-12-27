$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Observation only. No sockets, protocol writes, retries or target discovery.
$script:TcpOutcomeBinding=$null
$script:TcpOutcomeRoles=@{}
function New-EccTcpCommandOutcome {
    param([ValidateSet('rcon','telnet')][string]$Role)
    @{Id=[guid]::NewGuid().ToString('N');Role=$Role;Clock=[Diagnostics.Stopwatch]::StartNew();Receipt=$null;Complete=$false;
      Phase='prepare';FailurePhase='none';Failure='none';Connect='not_attempted';Auth='not_attempted';Command='not_attempted';
      PromptEnd='not_attempted';AuthEnd='not_attempted';ResponseEnd='not_attempted';ReadFailure='none';HeaderEof=$false;
      AuthFrames=0L;ResponseFrames=0L;OtherFrames=0L;InvalidFrames=0L;BytesRead=$null;PromptLines=0L;AuthLines=0L;ResponseLines=0L;ResponseCharacters=0L;
      InitialWrite='not_attempted';ExitWrite='not_attempted';LegacySuccess=$false;Outcome='interrupted'}
}
function Get-EccTcpFailureKind {
    param($ErrorRecord)
    $cause=$ErrorRecord.Exception
    try{$cause=$cause.GetBaseException()}catch{}
    if($cause -is [IO.EndOfStreamException]){'eof'}
    elseif($cause -is [TimeoutException]){'timeout'}
    elseif($cause -is [IO.IOException]){'io'}
    elseif($cause -is [OperationCanceledException]){'cancelled'}
    elseif($cause -is [UnauthorizedAccessException]){'access'}
    else{'other'}
}
function Complete-EccTcpCommandOutcome {
    param($Observation,$State,$Result)
    if($null -eq $Observation -or $Observation.Complete){return};$Observation.Complete=$true
    try{
        $bound=$null;if($script:TcpOutcomeBinding){$bound=$script:TcpOutcomeBinding.Target}
        if(-not [object]::ReferenceEquals($bound,$State)){$script:TcpOutcomeRoles=@{};$script:TcpOutcomeBinding=if($null -ne $State){[WeakReference]::new($State)}else{$null}}
        if(-not $script:TcpOutcomeRoles.ContainsKey($Observation.Role)){$script:TcpOutcomeRoles[$Observation.Role]=@{Id=[guid]::NewGuid().ToString('N');Calls=0L;Issues=0L;Suppressed=0L;Active=$false;Clock=[Diagnostics.Stopwatch]::StartNew();LastNotice=0L}}
        $owner=$script:TcpOutcomeRoles[$Observation.Role];$owner.Calls++
        $issue=-not $Observation.LegacySuccess -or $Observation.Auth -eq 'unconfirmed' -or $Observation.ReadFailure -ne 'none' -or $Observation.InvalidFrames -gt 0 -or $Observation.ResponseEnd -in @('deadline','eof_before_output','read_error') -or ($Observation.Role -eq 'telnet' -and $Observation.Command -ne 'not_attempted' -and $Observation.ResponseEnd -ne 'prompt') -or $Observation.InitialWrite -eq 'threw' -or $Observation.ExitWrite -eq 'threw'
        $transition='none'
        if($issue){
            $owner.Issues++
            if(-not $owner.Active){$transition='first_issue';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            elseif($owner.Clock.ElapsedMilliseconds-$owner.LastNotice -ge 30000){$transition='summary';$owner.LastNotice=$owner.Clock.ElapsedMilliseconds}
            else{$owner.Suppressed++}
            $owner.Active=$true
        }elseif($owner.Active){$transition='later_boundary_observed';$owner.Active=$false}
        $row=@{id=$Observation.Id;observerId=$owner.Id;role=$Observation.Role;phase=$Observation.Phase;failurePhase=$Observation.FailurePhase;failure=$Observation.Failure;
          connect=$Observation.Connect;auth=$Observation.Auth;command=$Observation.Command;promptEnd=$Observation.PromptEnd;authEnd=$Observation.AuthEnd;responseEnd=$Observation.ResponseEnd;readFailure=$Observation.ReadFailure;
          authFrames=$Observation.AuthFrames;responseFrames=$Observation.ResponseFrames;otherFrames=$Observation.OtherFrames;invalidFrames=$Observation.InvalidFrames;bytesRead=$Observation.BytesRead;
          promptLines=$Observation.PromptLines;authLines=$Observation.AuthLines;responseLines=$Observation.ResponseLines;responseCharacters=$Observation.ResponseCharacters;
          initialWrite=$Observation.InitialWrite;exitWrite=$Observation.ExitWrite;legacySuccess=$Observation.LegacySuccess;outcome=$Observation.Outcome;returnedCharacters=[long]([string]$Result.Response).Length;
          elapsedMs=$Observation.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o');transition=$transition;calls=$owner.Calls;issueAttempts=$owner.Issues;suppressedAttempts=$owner.Suppressed;publication='not_requested';
          responseCompleteVerified=$false;gameAcknowledged=$false;hardDeadlineGuaranteed=$false;readLineDelimiterObserved=$false;byteCountBoundary='returned_readbytes_arrays_only'}
        try{if($null -ne $State){
            $row.publication='contended'
            if([Threading.Monitor]::TryEnter($State.SyncRoot)){
                try{
                    $latest=@{}
                    foreach($role in @('rcon','telnet')){if($State.TcpCommandHealth -and $State.TcpCommandHealth[$role]){$latest[$role]=$State.TcpCommandHealth[$role]}}
                    $prior=$null;if($latest[$Observation.Role]){$prior=$latest[$Observation.Role].Latest}
                    $copy=$row.Clone();$copy.publication='returned';$latest[$Observation.Role]=@{Latest=$copy;Previous=$prior};$State.TcpCommandHealth=$latest;$row.publication='returned'
                }finally{[Threading.Monitor]::Exit($State.SyncRoot)}
            }
        }}catch{$row.publication='failed'}
        $Observation.Receipt=$row
        if($null -ne $Result){$Result.Evidence=$row;$Result.SuccessMeaning='legacy_adapter_result';$Result.ResponseCompleteVerified=$false;$Result.GameAcknowledged=$false}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::TcpCommandOutcome($row)}}catch{}
        if($transition -ne 'none' -and $null -ne $State){
            $level=if($transition -eq 'later_boundary_observed'){'INFO'}else{'WARN'}
            try{if($null -ne $State.LogQueue){$State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$level][TcpCommandOutcome] role=$($row.role); transition=$transition; phase=$($row.phase); auth=$($row.auth); command=$($row.command); responseEnd=$($row.responseEnd); readFailure=$($row.readFailure); frames/lines/characters=$($row.responseFrames)/$($row.responseLines)/$($row.responseCharacters); suppressedAttempts=$($row.suppressedAttempts). Adapter return and response boundary do not verify complete output or game acknowledgement; polling does not guarantee a hard read deadline.")}}catch{}
        }
    }catch{} # Observation never changes a command result or replays input.
}
Export-ModuleMember -Function New-EccTcpCommandOutcome,Get-EccTcpFailureKind,Complete-EccTcpCommandOutcome

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.TcpCommandOutcome' $script:eccImportClock $false}
