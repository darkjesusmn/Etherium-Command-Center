$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Pure classification/publication only; no API, port, process or game probes.
function Get-EccReadinessSummary {
    param([string]$Source)
    switch($Source){
        api_response {'REST response observed; gameplay joinability unconfirmed.'}
        api_roster {'REST roster response observed; gameplay joinability unconfirmed.'}
        port_listener {'REST port listener observed; server ownership and gameplay joinability unconfirmed.'}
        game_signal {'Game readiness signal observed; a current player connection has not been tested.'}
        reported_players {'Players reported by the existing observation owner; a new player connection has not been tested.'}
        unavailable {'REST readiness evidence unavailable; gameplay joinability unconfirmed.'}
    }
}
function Get-EccReadinessShape {
    param($Value,[switch]$Roster)
    $shape='unrecognized';$count=$null
    if($null -eq $Value){$shape='not_returned'}
    elseif($Value -is [string]){$shape='unrecognized'}
    elseif($Value -is [Collections.IDictionary] -or $Value -is [pscustomobject]){
        $shape='object_unvalidated'
        if($Roster){
            $hasPlayers=if($Value -is [Collections.IDictionary]){$Value.Contains('players')}else{$null -ne $Value.PSObject.Properties['players']}
            if($hasPlayers -and $null -ne $Value.players -and $Value.players -is [Collections.IEnumerable] -and $Value.players -isnot [string] -and $Value.players -isnot [Collections.IDictionary]){$shape='roster_array';$count=[long]@($Value.players).Count}
        }
    }elseif($Value -is [Collections.IList]){$shape=if($Roster){'roster_array'}else{'array_unvalidated'};if($Roster){$count=[long]$Value.Count}}
    @{Shape=$shape;Count=$count}
}
function New-EccReadinessEvidence {
    param([ValidateSet('api_response','api_roster','port_listener','unavailable','game_signal','reported_players')][string]$Source='unavailable')
    @{Id=[guid]::NewGuid().ToString('N');Clock=[Diagnostics.Stopwatch]::StartNew();Receipt=$null;Source=$Source;Policy='no_promotion';
      StateSchema='not_requested';PlayersSchema='not_returned';StateAuth='not_attempted';PlayersAuth='not_attempted';StateStatus=$null;PlayersStatus=$null;
      Listener='not_queried';ListenerCount=0L;MatchingPids=0L;UnknownPids=0L;ReportedPlayers=$null}
}
function Set-EccReadinessListenerEvidence {
    param($Observation,$Connections,$PublishedEntry)
    # Match only already-returned listener PIDs to the already-published root.
    # A PID match is explicitly not fresh process identity or ownership proof.
    $all=@($Connections);$matches=0L;$unknown=0L;$other=0L
    foreach($connection in $all){
        $ownerNumber=0L
        if(-not [long]::TryParse([string]$connection.OwningProcess,[ref]$ownerNumber) -or $ownerNumber -le 0){$unknown++}
        elseif($PublishedEntry -and [string]$PublishedEntry.Pid -eq [string]$ownerNumber){$matches++}
        else{$other++}
    }
    $Observation.ListenerCount=[long]$all.Count;$Observation.MatchingPids=$matches;$Observation.UnknownPids=$unknown
    $Observation.Listener=if(-not $all.Count){'none'}elseif($matches -eq $all.Count){'published_pid_match'}elseif($unknown -eq $all.Count){'unknown_owner'}elseif($other -eq $all.Count){'unrelated_pid'}else{'mixed_owners'}
}
function Publish-EccReadinessEvidence {
    param($Observation,$State,[string]$Prefix)
    try{
        $key=$Prefix.ToUpperInvariant();$row=$null
        # Scalar session context, not a retained Process/stream/entry reference.
        $session='unpublished'
        try{if($State.RunningServers[$key]){$entry=$State.RunningServers[$key];$ticks=0L;if($entry.StartTime){$ticks=([datetime]$entry.StartTime).ToUniversalTime().Ticks};$session=([string]$entry.Pid)+':'+$ticks}}catch{$session='unknown'}
        if(-not [Threading.Monitor]::TryEnter($State.SyncRoot)){return}
        try{
            if(-not $State.ReadinessHealth){$State.ReadinessHealth=[hashtable]::Synchronized(@{})}
            $prior=$State.ReadinessHealth[$key]
            if(-not $prior -or $prior.Session -ne $session){$prior=@{Session=$session;Id=[guid]::NewGuid().ToString('N');Calls=0L;Changes=0L;Suppressed=0L;LastNoticeTicks=0L;Latest=$null;Previous=$null}}
            $old=$prior.Latest;$prior.Calls++
            $rank=@{unavailable=0;port_listener=1;api_response=2;api_roster=3;game_signal=4;reported_players=5}
            $best=$Observation.Source;$bestAt=[datetime]::UtcNow.ToString('o')
            if($old -and $rank[$old.strongest] -gt $rank[$best]){$best=$old.strongest;$bestAt=$old.strongestObservedUtc}
            $signature=@($Observation.Source,$Observation.Policy,$Observation.StateSchema,$Observation.PlayersSchema,$Observation.StateAuth,$Observation.PlayersAuth,$Observation.Listener,$Observation.ReportedPlayers) -join '|'
            $changed=-not $old -or $prior.Signature -ne $signature
            $transition='none';$now=[datetime]::UtcNow.Ticks
            if($changed){$transition=if($old){'evidence_changed'}else{'first_observation'};$prior.Changes++}
            elseif($Observation.Source -in @('port_listener','unavailable')){
                if($now-$prior.LastNoticeTicks -ge [timespan]::FromSeconds(30).Ticks){$transition='summary'}else{$prior.Suppressed++}
            }
            if($transition -ne 'none'){$prior.LastNoticeTicks=$now}
            $row=@{id=$Observation.Id;observerId=$prior.Id;source=$Observation.Source;strongest=$best;strongestObservedUtc=$bestAt;policy=$Observation.Policy;
              stateSchema=$Observation.StateSchema;playersSchema=$Observation.PlayersSchema;stateAuth=$Observation.StateAuth;playersAuth=$Observation.PlayersAuth;stateStatus=$Observation.StateStatus;playersStatus=$Observation.PlayersStatus;
              listener=$Observation.Listener;listenerCount=$Observation.ListenerCount;matchingPublishedPids=$Observation.MatchingPids;unknownOwnerPids=$Observation.UnknownPids;reportedPlayers=$Observation.ReportedPlayers;
              calls=$prior.Calls;changes=$prior.Changes;suppressed=$prior.Suppressed;transition=$transition;observedUtc=[datetime]::UtcNow.ToString('o');elapsedMs=$Observation.Clock.ElapsedMilliseconds;
              gameplayJoinabilityVerified=$false;listenerIdentityRevalidated=$false;authenticationRequiredVerified=$false}
            $prior.Previous=$old;$prior.Latest=$row.Clone();$prior.Signature=$signature;$State.ReadinessHealth[$key]=$prior
            $Observation.Receipt=$row
            # Attach evidence to an existing runtime entry without altering its
            # Code/Badge/Detail/Since or dispatching another runtime transition.
            if($State.ServerRuntimeState -and $State.ServerRuntimeState[$key]){$State.ServerRuntimeState[$key]['ReadinessEvidence']=$row.Clone()}
        }finally{[Threading.Monitor]::Exit($State.SyncRoot)}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::ReadinessEvidence($row)}}catch{}
        if($row.transition -ne 'none'){
            $level=if($Observation.Source -in @('port_listener','unavailable')){'WARN'}else{'INFO'}
            try{if($null -ne $State.LogQueue){$State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$level][ReadinessEvidence] source=$($row.source); strongestPreviouslyObserved=$($row.strongest); API state/players=$($row.stateSchema)/$($row.playersSchema); auth observations=$($row.stateAuth)/$($row.playersAuth); listener=$($row.listener); listeners=$($row.listenerCount); suppressed=$($row.suppressed). $(Get-EccReadinessSummary $row.source) A previously stronger observation is not current connection proof.")}}catch{}
        }
    }catch{} # Evidence never authorizes/promotes/replays a server action.
}
Export-ModuleMember -Function Get-EccReadinessSummary,Get-EccReadinessShape,New-EccReadinessEvidence,Set-EccReadinessListenerEvidence,Publish-EccReadinessEvidence

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ReadinessEvidence' $script:eccImportClock $false}
