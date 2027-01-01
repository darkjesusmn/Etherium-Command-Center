$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot Operations.psm1)
Import-Module (Join-Path $PSScriptRoot ConfigDocuments.psm1)
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1)

function Copy-EccProfileData {
    param($Value)
    if($null -eq $Value){return $null}
    if($Value -is [Collections.IDictionary]){$copy=@{};foreach($key in $Value.Keys){$copy[$key]=Copy-EccProfileData $Value[$key]};return $copy}
    if($Value -is [Management.Automation.PSCustomObject]){$copy=@{};foreach($p in $Value.PSObject.Properties){$copy[$p.Name]=Copy-EccProfileData $p.Value};return $copy}
    if($Value -is [Collections.IEnumerable] -and $Value -isnot [string]){$items=@(foreach($item in $Value){Copy-EccProfileData $item});return ,$items}
    return $Value
}
function ConvertTo-EccProfileCanonical {
    param($Value)
    if($Value -is [Collections.IDictionary]){$result=[ordered]@{};foreach($key in @($Value.Keys|Sort-Object)){$result[$key]=ConvertTo-EccProfileCanonical $Value[$key]};return $result}
    if($Value -is [Collections.IEnumerable] -and $Value -isnot [string]){return ,@(foreach($item in $Value){ConvertTo-EccProfileCanonical $item})}
    return $Value
}
function Merge-EccProfileSave {
    param($Saved,$Submitted,$Current)
    $merged=Copy-EccProfileData $Saved;$retained=$false
    if($Current -and $Submitted){
        foreach($key in $Current.Keys){
            $before=ConvertTo-EccProfileCanonical $Submitted[$key]|ConvertTo-Json -Depth 30 -Compress
            $now=ConvertTo-EccProfileCanonical $Current[$key]|ConvertTo-Json -Depth 30 -Compress
            if($before -cne $now){$merged[$key]=Copy-EccProfileData $Current[$key];$retained=$true}
        }
    }
    return @{Profile=$merged;RetainedNewerSettings=$retained}
}
function Read-EccProfileSet {
    param([string]$Root,$Operation)
    $traceDecisions=$null -ne $Operation.PSObject.Methods['TraceDecision']
    Import-Module (Join-Path $PSScriptRoot ProfileManager.psm1)
    $manager=Get-Module ProfileManager
    $profiles=@{};$sources=@{}
    $files=@(Get-ChildItem -LiteralPath $Root -Filter '*.json' -File -ErrorAction Stop);$index=0
    if($traceDecisions){$Operation.TraceDecision('profile-files-enumerated',$files.Count)}
    foreach($file in $files){
        $Operation.ThrowIfCancellationRequested();$Operation.Report('Reading profile: '+$file.Name,$index,$files.Count);$index++
        try{
            $read=[Ecc.ConfigFiles]::Read($file.FullName,$Operation)
            if($traceDecisions){$Operation.TraceDecision('profile-file-read',$index)}
            $profile=Copy-EccProfileData ($read.Text|ConvertFrom-Json -ErrorAction Stop)
            if($traceDecisions){$Operation.TraceDecision('profile-json-parsed',$index)}
            $profile=& $manager {param($p)_AssertProfileStructure -Profile $p;_NormalizeProfileSchema -Profile $p;Test-ProfileSafety -Profile $p|Out-Null;return $p} $profile
            [void](Update-EccFikaAutoEnable $profile)
            if($traceDecisions){$Operation.TraceDecision('profile-schema-validated',$index)}
            $prefix=([string]$profile.Prefix).ToUpperInvariant()
            if(-not $prefix){if($traceDecisions){$Operation.TraceDecision('profile-prefix-missing',$index)};throw 'Profile has no prefix.'}
            if($profiles.ContainsKey($prefix)){if($traceDecisions){$Operation.TraceDecision('profile-prefix-duplicate',$index)};throw "Duplicate profile prefix $prefix."}
            $profiles[$prefix]=$profile;$sources[$prefix]=@{Path=$file.FullName;Hash=$read.Hash}
            if($traceDecisions){$Operation.TraceDecision('profile-accepted',$profiles.Count)}
        }catch{if($traceDecisions){$Operation.TraceDecision('profile-read-failed',$index)};throw "Could not read profile '$($file.Name)': $($_.Exception.Message)"}
    }
    if($traceDecisions){$Operation.TraceDecision('profile-set-ready',$profiles.Count)}
    return @{Profiles=$profiles;Sources=$sources}
}
function Assert-EccProfileRemovalOwnership {
    param([hashtable]$SharedState,[string]$Prefix)
    $key=$Prefix.ToUpperInvariant()
    if(-not $SharedState -or -not $SharedState.Profiles -or -not $SharedState.Profiles.ContainsKey($key)){throw 'The selected profile is no longer available.'}
    foreach($name in @('RunningServers','FikaHeadlessManagers','PendingAutoRestarts','PendingScheduledRestarts')){
        if($SharedState[$name] -and $SharedState[$name].ContainsKey($key)){throw "Stop profile $key and its pending server/Fika work before removing it."}
    }
    $runtime=$null;if($SharedState.ServerRuntimeState){$runtime=$SharedState.ServerRuntimeState[$key]}
    if($runtime -and [string]$runtime.Code -in @('starting','restarting','stopping','waiting_restart','waiting_first_player','idle_shutdown','online')){throw "Profile $key has active server work. Stop it before removing it."}
}
function _NewEccProfileStage {
    param([string]$Action,$Operation)
    # One current call owns its exact generated stage path and file. This is not
    # a global recovery registry; private receipts may end with pipeline disposal.
    $c=@{OwnerId=[guid]::NewGuid().ToString('N');Action=$Action.ToLowerInvariant();Started=[datetime]::UtcNow;Clock=[Diagnostics.Stopwatch]::StartNew();Phase='preparation';Phases=@{};Stage=$null;Staged=$null;NativeAttempted=$false;ResultReady=$false;PrimaryFailure=$null;FailureRecord=$null;CleanupFileFailure=$null;CleanupDirectoryFailure=$null;FileCleanup='not_selected';DirectoryCleanup='not_selected';Span=$null;Finished=$false;ObserverFailure=$null}
    $c.NativeReceipt=if($Action -eq 'Create'){[Ecc.ConfigFiles]::NewCreateReceipt()}else{[Ecc.ConfigFiles]::NewSaveReceipt()}
    try{$c.Span=[Ecc.Diagnostics]::Begin(('worker:profile-staging-'+$c.Action),'ProfileStore',$null);[Ecc.Diagnostics]::ProfileStageBoundary($c,$Operation,'started')}catch{$c.ObserverFailure=$_}
    return $c
}
function _CompleteEccProfileStage {
    param([hashtable]$Context,$Operation)
    $c=$Context;if($c.Finished){return};$c.Finished=$true
    if(-not $c.Phases.ContainsKey('preparation')){$c.Phases.preparation=$c.Clock.Elapsed.TotalMilliseconds}
    $cleanupRecords=@{}
    # Independent nonrecursive attempts remove only this call's chosen file and
    # directory. A failed file delete must not prevent observing the directory;
    # unrelated contents are never deleted to make directory cleanup succeed.
    foreach($role in @('file','directory')){
        $watch=[Diagnostics.Stopwatch]::StartNew()
        try{
            if($role -eq 'file' -and $c.Staged){$c.FileCleanup='checking';if([IO.File]::Exists($c.Staged)){[IO.File]::Delete($c.Staged);$c.FileCleanup='delete_returned'}else{$c.FileCleanup='absent_observed'}}
            elseif($role -eq 'directory' -and $c.Stage){$c.DirectoryCleanup='checking';if([IO.Directory]::Exists($c.Stage)){[IO.Directory]::Delete($c.Stage,$false);$c.DirectoryCleanup='delete_returned'}else{$c.DirectoryCleanup='absent_observed'}}
        }catch{
            $cleanupRecords[$role]=$_
            if($role -eq 'file'){$c.CleanupFileFailure=$_.Exception;$c.FileCleanup='retained_unknown'}else{$c.CleanupDirectoryFailure=$_.Exception;$c.DirectoryCleanup='retained_unknown'}
        }finally{$watch.Stop();$c.Phases['cleanup_'+$role]=$watch.Elapsed.TotalMilliseconds}
    }
    $c.Clock.Stop();$c.Ended=[datetime]::UtcNow;$c.ElapsedMs=$c.Clock.Elapsed.TotalMilliseconds
    try{
        if($c.PrimaryFailure){try{$c.PrimaryFailure.Data['Ecc.ProfileStageReceipt']=$c}catch{}}
        foreach($record in $cleanupRecords.Values){try{$record.Exception.Data['Ecc.ProfileStageReceipt']=$c}catch{}}
        if($c.PrimaryFailure){try{[Ecc.Diagnostics]::Error($c.Span,$c.PrimaryFailure.GetType().FullName,$null)}catch{if(-not $c.ObserverFailure){$c.ObserverFailure=$_}}}
        try{[Ecc.Diagnostics]::ProfileStageBoundary($c,$Operation,'finished')}catch{if(-not $c.ObserverFailure){$c.ObserverFailure=$_}}
    }finally{
        try{if($c.Span -and $c.Span.Outcome -ne 'exception'){$c.Span.Outcome=if($c.PrimaryFailure){'failed'}elseif($cleanupRecords.Count){'cleanup_failed'}else{'result_ready'}};[Ecc.Diagnostics]::End($c.Span)}catch{if(-not $c.ObserverFailure){$c.ObserverFailure=$_}}
    }
    # The caller's pending original throw wins. After otherwise successful work,
    # propagate the first cleanup ErrorRecord, retaining both independent causes.
    if(-not $c.PrimaryFailure){foreach($role in @('file','directory')){if($cleanupRecords.ContainsKey($role)){throw $cleanupRecords[$role]}}}
}
function Read-EccLaunchCatalogDocument {
    param($Path,$Operation)
    $phase='unreadable'
    try{
        $read=[Ecc.ConfigFiles]::Read($Path,$Operation)
        $phase='invalid'
        $catalog=Copy-EccProfileData ($read.Text|ConvertFrom-Json -ErrorAction Stop)
        if($catalog.Games -isnot [Collections.IDictionary]){throw 'Missing Games dictionary.'}
        $Operation.ThrowIfCancellationRequested()
        return @{Catalog=$catalog;PreparedUtc=[datetime]::UtcNow}
    }catch{
        $cause=$_.Exception.GetBaseException()
        if($cause -is [OperationCanceledException] -or $_.Exception -is [Management.Automation.PipelineStoppedException]){throw}
        if($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){$phase='missing'}
        # Keep the request failure private. The operation exposes its outer message.
        throw [IO.InvalidDataException]::new("Launch catalog $phase.",$_.Exception)
    }
}

function Invoke-EccProfileStore {
    param([string]$Action,$Arguments,$Operation)
    $Operation.ThrowIfCancellationRequested()
    if($Action -eq 'LaunchCatalog'){
        $Operation.Report('Reading launch argument catalog')
        $prepared=Read-EccLaunchCatalogDocument $Arguments.LaunchCatalogPath $Operation
        return @{Success=$true;Message='Launch argument catalog ready.';LaunchCatalog=$prepared.Catalog;LaunchPreparedUtc=$prepared.PreparedUtc}
    }
    if($Action -eq 'Refresh'){
        $Operation.Report('Reading command catalog')
        try{$catalog=Get-Content -LiteralPath $Arguments.CatalogPath -Raw -Encoding UTF8 -ErrorAction Stop|ConvertFrom-Json -ErrorAction Stop;if(-not $catalog.Games){throw 'Command catalog has no Games section.'}}
        catch{
            if($_.Exception.GetBaseException() -is [OperationCanceledException] -or $_.Exception -is [Management.Automation.PipelineStoppedException]){throw}
            throw [IO.InvalidDataException]::new('Could not read command catalog. Check file access and format.',$_.Exception)
        }
        $launchCatalog=$null;$prepared=$null
        if($Arguments.LaunchCatalogPath){
            $Operation.Report('Reading launch argument catalog')
            $prepared=Read-EccLaunchCatalogDocument $Arguments.LaunchCatalogPath $Operation
            $launchCatalog=$prepared.Catalog
        }
        $set=Read-EccProfileSet $Arguments.ProfilesDir $Operation
        return @{Success=$true;Message='Commands and profiles read successfully.';Catalog=$catalog;LaunchCatalog=$launchCatalog;LaunchPreparedUtc=$prepared.PreparedUtc;Profiles=$set.Profiles;Sources=$set.Sources}
    }
    Assert-EccPortableWrite $Arguments.ProfilesDir
    if($Action -eq 'Create'){
        $stage=$null;$staged=$null
        $stageContext=_NewEccProfileStage Create $Operation
        try{
            $Operation.Report('Checking existing profiles')
            [void][IO.Directory]::CreateDirectory($Arguments.ProfilesDir)
            $set=Read-EccProfileSet $Arguments.ProfilesDir $Operation
            $Operation.Report('Discovering server files and generating profile')
            $profile=New-GameProfile -FolderPath $Arguments.FolderPath -GameName $Arguments.GameName -KnownGame $Arguments.KnownGame -Prefix $Arguments.Prefix -ForceGeneric:([bool]$Arguments.ForceGeneric) -Operation $Operation
            $Operation.ThrowIfCancellationRequested()
            if($Arguments.ConfigFolder){
                if(-not [IO.Directory]::Exists($Arguments.ConfigFolder)){throw "Config folder not found: $($Arguments.ConfigFolder)"}
                $profile.ConfigRoot=$Arguments.ConfigFolder
            }
            $prefix=([string]$profile.Prefix).ToUpperInvariant();$profile.Prefix=$prefix
            if(-not $prefix){throw 'Profile prefix must not be empty.'}
            if($set.Profiles.ContainsKey($prefix) -or ($Arguments.SharedState -and $Arguments.SharedState.Profiles.ContainsKey($prefix))){throw "Another profile already uses prefix $prefix. Choose a different prefix and retry."}
            $Operation.Report('Validating and serializing new profile')
            $stage=Join-Path $Arguments.ProfilesDir ('.ecc-profile-stage-'+[guid]::NewGuid().ToString('N'))
            $stageContext.Stage=$stage
            $safeName=([string]$profile.GameName -replace '[\\/:*?"<>|]', '_') -replace '\s+', '_'
            $staged=Join-Path $stage ($safeName+'.json')
            $stageContext.Staged=$staged
            $staged=Save-GameProfile -Profile $profile -ProfilesDir $stage
            $stageContext.Staged=$staged
            $text=[IO.File]::ReadAllText($staged,[Text.Encoding]::UTF8)
            # Recheck other profile files after discovery before committing; ECC work is serialized.
            $set=Read-EccProfileSet $Arguments.ProfilesDir $Operation
            if($set.Profiles.ContainsKey($prefix) -or ($Arguments.SharedState -and $Arguments.SharedState.Profiles.ContainsKey($prefix))){throw "Another profile already uses prefix $prefix. Choose a different prefix and retry."}
            $stageContext.Phases.preparation=$stageContext.Clock.Elapsed.TotalMilliseconds;$stageContext.Phase='native';$stageContext.NativeAttempted=$true;$nativeClock=[Diagnostics.Stopwatch]::StartNew()
            try{$created=[Ecc.ConfigFiles]::Create($Arguments.ProfilesDir,$safeName+'.json',$text,$Operation,$stageContext.NativeReceipt)}finally{$stageContext.Phases.native=$nativeClock.Elapsed.TotalMilliseconds}
            $stageContext.ResultReady=$true
            return @{Success=$true;Message='Profile created successfully.';Profile=$profile;Path=$created.Path;Hash=$created.Hash;StageReceipt=$stageContext}
        }catch{$stageContext.PrimaryFailure=$_.Exception;$stageContext.FailureRecord=$_;throw}
        finally{
            _CompleteEccProfileStage $stageContext $Operation
        }
    }
    if($Action -eq 'Remove'){
        $prefix=([string]$Arguments.Before.Prefix).ToUpperInvariant()
        if(-not $prefix){throw 'Select a profile before removing it.'}
        Assert-EccProfileRemovalOwnership $Arguments.SharedState $prefix
        $Operation.Report('Checking server ownership before profile removal')
        Import-Module (Join-Path $PSScriptRoot ServerManager.psm1) -ErrorAction Stop
        Initialize-ServerManager $Arguments.SharedState
        [void](Sync-RunningServersFromProcesses -SharedState $Arguments.SharedState -RequireProfileEvidence)
        Assert-EccProfileRemovalOwnership $Arguments.SharedState $prefix
        $set=Read-EccProfileSet $Arguments.ProfilesDir $Operation
        if(-not $set.Profiles.ContainsKey($prefix)){throw "Profile $prefix is missing on disk. Reload before removing it."}
        $source=$set.Sources[$prefix]
        if($Arguments.Source){
            if([IO.Path]::GetFullPath($Arguments.Source.Path) -ine [IO.Path]::GetFullPath($source.Path) -or $Arguments.Source.Hash -cne $source.Hash){throw 'Profile source changed. Reload before removing it.'}
        }
        $before=Copy-EccProfileData $Arguments.Before;$manager=Get-Module ProfileManager
        $before=& $manager {param($p)_AssertProfileStructure -Profile $p;_NormalizeProfileSchema -Profile $p;return $p} $before
        $expected=ConvertTo-EccProfileCanonical $before|ConvertTo-Json -Depth 30 -Compress
        $actual=ConvertTo-EccProfileCanonical $set.Profiles[$prefix]|ConvertTo-Json -Depth 30 -Compress
        if($expected -cne $actual){throw 'Profile changed outside ECC. Reload before removing it.'}
        Assert-EccProfileRemovalOwnership $Arguments.SharedState $prefix
        $removed=[Ecc.ConfigFiles]::Remove($Arguments.ProfilesDir,[IO.Path]::GetFileName($source.Path),$source.Hash,$Operation)
        return @{Success=$true;Message='Profile removed; recovery copy retained.';Prefix=$prefix;Path=$removed.Path;Recovery=$removed.Recovery}
    }
    if($Action -ne 'Save'){throw 'Unknown profile store action.'}
    $set=Read-EccProfileSet $Arguments.ProfilesDir $Operation
    $oldPrefix=[string]$Arguments.Before.Prefix;$oldPrefix=$oldPrefix.ToUpperInvariant()
    if(-not $set.Profiles.ContainsKey($oldPrefix)){throw "Profile $oldPrefix is missing on disk. Reload profiles before saving; your edits remain available."}
    $manager=Get-Module ProfileManager
    $before=Copy-EccProfileData $Arguments.Before
    $before=& $manager {param($p)_AssertProfileStructure -Profile $p;_NormalizeProfileSchema -Profile $p;return $p} $before
    $expected=ConvertTo-EccProfileCanonical $before|ConvertTo-Json -Depth 30 -Compress
    $actual=ConvertTo-EccProfileCanonical $set.Profiles[$oldPrefix]|ConvertTo-Json -Depth 30 -Compress
    if($expected -cne $actual){throw 'Profile changed outside this editor. Reload before saving; your edits remain available.'}
    $profile=Copy-EccProfileData $Arguments.Profile
    if($Arguments.JsonFields){
        foreach($key in $Arguments.JsonFields.Keys){
            $Operation.Report('Parsing profile field: '+$key)
            $Operation.ThrowIfCancellationRequested()
            try{
                $text=[string]$Arguments.JsonFields[$key]
                if($text){
                    $parsed=$text|ConvertFrom-Json -ErrorAction Stop
                    # PowerShell enumerates JSON arrays, including emitting nothing for [].
                    # Preserve the field's explicit array shape across empty/singleton saves.
                    if($text.TrimStart().StartsWith('[')){$profile[$key]=@(foreach($item in @($parsed)){Copy-EccProfileData $item})}
                    else{$profile[$key]=Copy-EccProfileData $parsed}
                }else{$profile[$key]=@{}}
            }
            catch{throw "Invalid JSON for profile field '$key': $($_.Exception.Message)"}
        }
    }
    $newPrefix=([string]$profile.Prefix).ToUpperInvariant();$profile.Prefix=$newPrefix
    if($newPrefix -ne $oldPrefix){
        if($set.Profiles.ContainsKey($newPrefix)){throw "Another profile already uses prefix $newPrefix."}
        if($Arguments.SharedState -and $Arguments.SharedState.RunningServers.ContainsKey($oldPrefix)){throw 'Stop this profile before changing its prefix.'}
    }
    $stage=Join-Path $Arguments.ProfilesDir ('.ecc-profile-stage-'+[guid]::NewGuid().ToString('N'))
    $stageContext=_NewEccProfileStage Save $Operation;$stageContext.Stage=$stage
    try{
        $Operation.Report('Validating and preparing profile save')
        $profile=& $manager {param($p)_AssertProfileStructure -Profile $p;_NormalizeProfileSchema -Profile $p;Test-ProfileSafety -Profile $p|Out-Null;return $p} $profile
        $safeName=([string]$profile.GameName -replace '[\\/:*?"<>|]', '_') -replace '\s+', '_'
        $staged=Join-Path $stage ($safeName+'.json')
        $stageContext.Staged=$staged
        $staged=Save-GameProfile -Profile $profile -ProfilesDir $stage
        $stageContext.Staged=$staged
        $Operation.ThrowIfCancellationRequested()
        $source=$set.Sources[$oldPrefix];$text=[IO.File]::ReadAllText($staged,[Text.Encoding]::UTF8)
        $Operation.Report('Writing profile: '+[IO.Path]::GetFileName($source.Path))
        $stageContext.Phases.preparation=$stageContext.Clock.Elapsed.TotalMilliseconds;$stageContext.Phase='native';$stageContext.NativeAttempted=$true;$nativeClock=[Diagnostics.Stopwatch]::StartNew()
        try{$saved=[Ecc.ConfigFiles]::SaveOwned($Arguments.ProfilesDir,[IO.Path]::GetFileName($source.Path),$text,$source.Hash,65001,$true,$Operation,$stageContext.NativeReceipt)}finally{$stageContext.Phases.native=$nativeClock.Elapsed.TotalMilliseconds}
        # ConfigFiles.Save has committed the file. Diagnostic comparison/admission is
        # independent: a broken sink must not report this write as uncommitted.
        $stageContext.Phase='publication';$publicationClock=[Diagnostics.Stopwatch]::StartNew()
        # Canonical mode gates the comparison work as well as its output. Keep
        # property names/values private; report only a count of current entries.
        try{if(Test-EccHumanDebugEnabled $Arguments.SharedState.Settings){
            $changed=@(foreach($key in $profile.Keys){
                $old=ConvertTo-EccProfileCanonical $before[$key]|ConvertTo-Json -Depth 30 -Compress
                $new=ConvertTo-EccProfileCanonical $profile[$key]|ConvertTo-Json -Depth 30 -Compress
                if($old -cne $new){$key}
            })
            [void](Write-EccDiagnosticQueue $Arguments.SharedState ProfileStore ('ECC saved the profile on caller thread {0}; {1} current field entries differ from the editor baseline. Storage call returned in {2:N2}ms; readback verification={3}. UI application is pending. Save attempt {4}, started UTC {5:o}; this is an earlier save observation, not a fresh check of the file.' -f [Threading.Thread]::CurrentThread.ManagedThreadId,$changed.Count,$stageContext.Phases.native,$stageContext.NativeReceipt.Verification,$stageContext.OwnerId,$stageContext.Started) DEBUG)
        }}catch{Set-EccDiagnosticPublication $Arguments.SharedState ProfileStore Failed}finally{$stageContext.Phases.publication=$publicationClock.Elapsed.TotalMilliseconds}
        $stageContext.ResultReady=$true
        return @{Success=$true;Message='Profile saved successfully.';Profile=$profile;OldPrefix=$oldPrefix;SharedAtSubmit=$Arguments.SharedAtSubmit;Path=$source.Path;Hash=$saved.Hash;Backup=$saved.Backup;StageReceipt=$stageContext}
    }catch{$stageContext.PrimaryFailure=$_.Exception;$stageContext.FailureRecord=$_;throw}finally{
        # Only this exact, locally-created stage and its one generated file are removed.
        _CompleteEccProfileStage $stageContext $Operation
    }
}
function Start-EccProfileStoreWork {
    param([string]$Action,[hashtable]$Arguments,[Windows.Forms.Form]$Owner,[scriptblock]$OnCompleted,[scriptblock]$OnDiscarded)
    $shared=$Arguments.SharedState;$callback=$OnCompleted
    if($Action -eq 'Remove'){
        try{Assert-EccProfileRemovalOwnership $shared ([string]$Arguments.Before.Prefix)}
        catch{
            $rejected=[Ecc.OperationAdmission]::new();$rejected.Reason=$_.Exception.Message
            if($shared.EccOperations.View){$shared.EccOperations.View.SetNotice($rejected.Reason)}
            if($shared.LogQueue){$shared.LogQueue.Enqueue('[WARN][ProfileStore] '+$rejected.Reason)}
            return $rejected
        }
    }
    if($shared -and $shared.EccOperations){
        $active=@($shared.EccOperations.Manager.GetSnapshots()|Where-Object { $_.State -in @('Queued','Running') -and $_.ResourceKey -like 'server:*' })
        $prefix=if($Arguments.Before){[string]$Arguments.Before.Prefix}else{''}
        if($Action -in @('Save','Remove')){$active=@($active|Where-Object ResourceKey -eq ('server:'+$prefix.ToUpperInvariant()))}
        if($active.Count){
            $rejected=[Ecc.OperationAdmission]::new();$rejected.Reason='A server operation is still active. Retry the profile operation after it finishes.'
            $shared.EccOperations.View.SetNotice($rejected.Reason)
            if($shared.LogQueue){$shared.LogQueue.Enqueue('[WARN][ProfileStore] '+$rejected.Reason)}
            return $rejected
        }
    }
    $complete={param($record,$data)try{if($callback){& $callback $record $data}}finally{if($shared){$shared.ProfileStoreBusy=$false}}}.GetNewClosure()
    $discardAction=$OnDiscarded
    $discard={param($record)try{if($discardAction){& $discardAction $record}}finally{if($shared){$shared.ProfileStoreBusy=$false}}}.GetNewClosure()
    $admission=Start-EccOperation -Name ('Profile store - '+$Action) -ResourceKey 'profile-store' -Owner $Owner -CanCancel:($Action -eq 'Refresh') -OnCompleted $complete -OnDiscarded $discard -Arguments @{Action=$Action;Payload=$Arguments;Module=(Join-Path $PSScriptRoot ProfileStore.psm1)} -Worker {
        param($Operation,$Arguments)
        Import-Module $Arguments.Module -ErrorAction Stop
        try{Invoke-EccProfileStore $Arguments.Action $Arguments.Payload $Operation}finally{$Arguments.Payload.Clear()}
    }
    if($admission.Accepted -and $shared){$shared.ProfileStoreBusy=$true}
    return $admission
}
Export-ModuleMember -Function Copy-EccProfileData,Merge-EccProfileSave,Invoke-EccProfileStore,Start-EccProfileStoreWork

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ProfileStore' $script:eccImportClock $false}
