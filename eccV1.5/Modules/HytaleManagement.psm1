$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot 'Operations.psm1')
Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1')
if(-not ('Ecc.HytaleTransfers' -as [type])){
    Add-Type -LiteralPath (Join-Path $PSScriptRoot 'HytaleTransfers.cs') -ReferencedAssemblies @('System.Core','System.IO.Compression','System.IO.Compression.FileSystem')
}
function _HTrace($operation,[string]$decision,[long]$count=1){
    # Fixed authored decisions only; native allowlisting/bounds/privacy remain authoritative.
    if($operation){try{[void]$operation.TraceDecision($decision,$count)}catch{}}
}
function _HRoot($Profile){
    $path=[string]$Profile.FolderPath;if(-not $path){$path=[string]$Profile.ConfigRoot}
    if(-not $path){throw 'This Hytale profile has no server folder.'}
    [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($path))
}
function _HMap($value){
    if($null -eq $value){return $null}
    if($value -is [Collections.IDictionary]){$map=@{};foreach($key in $value.Keys){$map[$key]=_HMap $value[$key]};return $map}
    if($value -is [pscustomobject]){$map=@{};foreach($p in $value.PSObject.Properties){$map[$p.Name]=_HMap $p.Value};return $map}
    if($value -is [array]){return ,@($value|ForEach-Object {_HMap $_})}
    return $value
}
function _HRead($root,$name,$versions=$null){
    $path=[Ecc.HytaleTransfers]::Child($root,$name)
    if(-not [IO.File]::Exists($path)){if($null -ne $versions){$versions[$name]='missing'};return @{}}
    $lease=if($null -ne $versions){[IO.File]::OpenRead($path)}
    try{
        if($lease){$versions[$name]=(Get-FileHash -InputStream $lease -Algorithm SHA256).Hash}
        $map=_HMap (Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop|ConvertFrom-Json -ErrorAction Stop)
    }finally{if($lease){$lease.Dispose()}}
    if($map -isnot [hashtable]){throw "$name must contain a JSON object."};$map
}
function _HWrite($root,$name,$map,$change=$null){
    $text=$map|ConvertTo-Json -Depth 16
    if($change){$change.InstallMap($text)}
    else{[Ecc.HytaleTransfers]::WriteAtomic([Ecc.HytaleTransfers]::Child($root,$name),$text)}
}
function _HName($name){
    if(-not $name -or [IO.Path]::GetFileName($name) -ne $name -or $name -match '[\\/:]' -or $name -notmatch '\.jar$'){throw 'Select a valid mod JAR filename.'};$name
}
function _HModPath($root,$parameters){
    $name=_HName ([string]$parameters.FileName)
    $folder=if($parameters.Status -eq 'Disabled'){'mods_disabled'}elseif($parameters.Status -eq 'Enabled'){'mods'}else{throw 'Unknown mod enabled/disabled state.'}
    [Ecc.HytaleTransfers]::Child($root,"$folder/$name")
}
function _HDownloader($root,$profile){if($profile.DownloaderPath){[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$profile.DownloaderPath))}else{[Ecc.HytaleTransfers]::Child($root,'hytale-downloader-windows-amd64.exe')}}
function _HAuthOutcome {
    param([ValidateSet('manual_send','lease_open')][string]$Phase,
        [ValidateSet('returned','unconfirmed','refused','cancelled','failed')][string]$Outcome,
        $Failure=$null)
    $category='none'
    if($Failure){
        $cause=$Failure.Exception.GetBaseException()
        $category=if($cause -is [OperationCanceledException]){'cancelled'}elseif($cause -is [UnauthorizedAccessException]){'access_denied'}elseif($cause -is [IO.IOException]){'io'}elseif($cause -is [ObjectDisposedException]){'disposed'}elseif($cause -is [InvalidOperationException]){'invalid_operation'}else{'other'}
    }
    $health=@{Phase=$Phase;Outcome=$Outcome;FailureType=$category;Authentication='not_assessed'}
    try{if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::Note('hytale-auth-'+$Phase+'-'+$Outcome+'-'+$category)}}catch{}
    return $health
}
function _HAcquireDownloaderLease($root,$operation=$null){
    _HTrace $operation 'hytale-lease-wait'
    $path=[Ecc.HytaleTransfers]::Child($root,'.ecc-downloader-auth.lock')
    try{$lease=[IO.File]::Open($path,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None);_HTrace $operation 'hytale-lease-acquired';return $lease}catch{
        $null=_HAuthOutcome lease_open refused $_
        _HTrace $operation 'hytale-lease-refused'
        throw 'Another downloader action is active for this folder, or its login lock cannot be opened. Finish it or check folder permissions.'
    }
}
function _HVersion([string]$text){
    $match=[regex]::Match($text,'(?m)^\s*(?:Version:\s*)?(\d{4}\.\d{2}\.\d{2}-[A-Za-z0-9._-]+|\d+\.\d+\.\d+(?:[-+][A-Za-z0-9._-]+)?)\s*$')
    if($match.Success){$match.Groups[1].Value}else{$null}
}
function _HDeviceRun($exe,$arguments,$root,$seconds,$operation,$prompt){
    $run=[Ecc.HytaleTransfers]::RunDeviceCommand($exe,$arguments,$root,$seconds,$operation,$prompt)
    if($run.ExitCode -ne 0){
        $failure=[IO.IOException]::new('Hytale downloader command failed.')
        $failure.Data['Ecc.DownloaderFailure']=$run.FailureKind
        $failure.Data['Ecc.DownloaderExit']=[int]$run.ExitCode
        throw $failure
    }
    if($arguments -like '-print-version*' -and !$run.Version){
        $failure=[IO.InvalidDataException]::new('Downloader returned no recognizable server version.')
        $failure.Data['Ecc.DownloaderFailure']='version'
        throw $failure
    }
    $run
}
function _HDownloaderLoginStatus($root,$operation){
    _HTrace $operation 'hytale-login-read-start'
    [Ecc.HytaleTransfers]::Check($operation)
    $stream=$null;$reader=$null;$raw=$null;$parsed=$null;$stage='Read'
    $state='Unavailable';$message='Saved downloader login could not be read. Check folder permissions and retry.'
    try{
        $stream=[IO.File]::Open([Ecc.HytaleTransfers]::Child($root,'.hytale-downloader-credentials.json'),[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
        if($stream.Length -gt 1MB){$state='Unavailable';$message='Saved downloader login exceeds the inspection limit. Check the credential file or use Renew Download Login.'}
        else{
            $reader=[IO.StreamReader]::new($stream);$raw=$reader.ReadToEnd();$stage='Parse'
            if(-not $raw.TrimStart().StartsWith('{')){throw 'Invalid credential shape'}
            $parsed=ConvertFrom-Json -InputObject $raw -ErrorAction Stop
            if($parsed -isnot [pscustomobject]){throw 'Invalid credential shape'}
            $state='Present';$message='Saved downloader login is present. Authentication and expiry are not verified.'
        }
    }catch{
        $cause=$_.Exception;while($cause.InnerException){$cause=$cause.InnerException}
        if($stage -eq 'Parse'){$state='Invalid';$message='Saved downloader login is not a JSON object. Use Renew Download Login to recover it.'}
        elseif($cause -is [IO.FileNotFoundException]){$state='Missing';$message='No saved downloader login was found. Use Renew Download Login.'}
    }finally{
        if($reader){$reader.Dispose()}elseif($stream){$stream.Dispose()}
        $raw=$null;$parsed=$null
        _HTrace $operation 'hytale-login-resources-released'
    }
    [Ecc.HytaleTransfers]::Check($operation)
    _HTrace $operation ('hytale-login-'+$state.ToLowerInvariant())
    @{State=$state;Message=$message;AuthenticationVerified=$false;ExpiryUtc=$null}
}
function _HFiles($root,$profile){
    $downloader=_HDownloader $root $profile;$items=@(foreach($pair in @(@('HytaleServer.jar',[Ecc.HytaleTransfers]::Child($root,'HytaleServer.jar')),@('Downloader',$downloader),@('Assets.zip',[Ecc.HytaleTransfers]::Child($root,'Assets.zip')))){
        [pscustomobject]@{Name=$pair[0];FullPath=$pair[1];Exists=[IO.File]::Exists($pair[1])}
    });$all=@($items|Where-Object {-not $_.Exists}).Count -eq 0
    @{Success=$all;Message=$(if($all){'All required files are present.'}else{'Missing required files.'});Data=@{InstallRoot=$root;DownloaderPath=$downloader;Items=$items;AllPresent=$all};Logs=@()}
}
function _HSnapshot($root,$profile,$prefix,$operation){
    _HTrace $operation 'hytale-snapshot-start'
    [Ecc.HytaleTransfers]::Report($operation,'Reading Hytale mod metadata')
    $metadata=_HRead $root 'cf_mod_metadata.json';$notes=_HRead $root 'mod_notes.json'
    $rows=[Collections.Generic.List[object]]::new()
    $missingFolders=0
    foreach($pair in @(@('mods','Enabled'),@('mods_disabled','Disabled'))){
        $directory=[Ecc.HytaleTransfers]::Child($root,$pair[0]);if(-not [IO.Directory]::Exists($directory)){$missingFolders++;continue}
        $files=@(Get-ChildItem -LiteralPath $directory -File -Filter '*.jar' -ErrorAction Stop|Sort-Object Name)
        for($i=0;$i -lt $files.Count;$i++){
            [Ecc.HytaleTransfers]::Check($operation);[Ecc.HytaleTransfers]::Report($operation,'Reading installed mods',$i+1,$files.Count)
            $file=$files[$i];$meta=$metadata[$file.Name];$base=$file.BaseName
            $display=([regex]::Replace($base,'(?i)[-_ ]?\d+(?:\.\d+)+(?:[-+._a-z0-9]+)?$','') -replace '[_\.]+',' ').Trim();if(-not $display){$display=$base}
            $version='Unknown';$match=[regex]::Match($base,'(?i)(\d+(?:\.\d+)+(?:[-+._a-z0-9]+)?)');if($match.Success){$version=$match.Groups[1].Value}
            $cf='Unlinked';if($meta){$cf='Linked; installed unknown';if($meta.InstalledSha256){$cf='Linked';if($meta.LatestKnownFileId -and $meta.LatestKnownFileId -ne $meta.FileId){$cf='Update avail'}};if($meta.CheckError){$cf='Check failed'}}
            $rows.Add([pscustomobject]@{DisplayName=$display;FileName=$file.Name;Status=$pair[1];Version=$version;CFStatus=$cf;FileSize=('{0:N1} MB' -f ($file.Length/1MB));FilePath=$file.FullName})
        }
    }
    $running=$false;if($prefix -and (Get-Command Get-ServerStatus -ErrorAction SilentlyContinue)){$running=[bool](Get-ServerStatus -Prefix $prefix).Running}
    _HTrace $operation 'hytale-snapshot-folders-missing' $missingFolders
    _HTrace $operation 'hytale-snapshot-mods' $rows.Count
    _HTrace $operation 'hytale-snapshot-ready'
    @{FileStatus=(_HFiles $root $profile);Rows=$rows.ToArray();Metadata=$metadata;Notes=$notes;Running=$running}
}
function _HApi($options,$route,$operation){
    _HTrace $operation 'hytale-api-start'
    [Ecc.HytaleTransfers]::Check($operation)
    if($script:ApiFixture){return & $script:ApiFixture $route}
    if(-not $options.ApiKey){_HTrace $operation 'hytale-api-key-missing';throw 'CurseForge API key is missing.'}
    $uri=([string]$options.ApiBase).TrimEnd('/')+'/'+$route
    # API keys are headers only; never include them in URLs, logs or error messages.
    try{
        _HTrace $operation 'hytale-api-attempt'
        $responseReceived=$false
        $response=Invoke-WebRequest -Uri $uri -Headers @{'x-api-key'=$options.ApiKey;Accept='application/json'} -UseBasicParsing -MaximumRedirection 0 -TimeoutSec 30 -ErrorAction Stop
        if([int]$response.StatusCode -notin 200..299){throw 'Unexpected CurseForge response status.'}
        $responseReceived=$true
        $parsed=$response.Content|ConvertFrom-Json -ErrorAction Stop
        _HTrace $operation 'hytale-api-success'
        $parsed
    }catch{
        if($responseReceived){_HTrace $operation 'hytale-api-json-failed'}
        else{try{if($_.Exception.Response){_HTrace $operation 'hytale-api-http-status' ([int]$_.Exception.Response.StatusCode)}}catch{}}
        _HTrace $operation 'hytale-api-failed'
        if($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -in @(401,403)){throw 'CurseForge rejected the API credentials or access permission.'}
        if($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 429){throw 'CurseForge rate limit reached. Wait before retrying.'}
        throw 'CurseForge request failed. Check connectivity and try again later.'
    }
}
function _HProject($options,[int]$id,$profile,$operation){
    _HTrace $operation 'hytale-project-start'
    if($id -le 0){_HTrace $operation 'hytale-project-id-refused';throw 'Enter a positive CurseForge project ID.'}
    [Ecc.HytaleTransfers]::Report($operation,"Reading CurseForge project $id")
    $project=(_HApi $options "mods/$id" $operation).data
    if(-not $project -or [int]$project.id -ne $id -or [int]$project.gameId -ne [int]$options.GameId){_HTrace $operation 'hytale-project-identity-refused';throw 'CurseForge project does not belong to Hytale.'}
    $files=[Collections.Generic.List[object]]::new();$offset=0;$pages=0
    do{
        $page=_HApi $options "mods/$id/files?pageSize=50&index=$offset" $operation
        $pages++
        foreach($file in @($page.data)){if($file){$files.Add($file)}}
        $offset+=@($page.data).Count
        $more=$page.pagination -and $offset -lt [int]$page.pagination.totalCount
        if($more -and -not @($page.data).Count){_HTrace $operation 'hytale-project-history-incomplete';throw 'CurseForge returned an incomplete file history; no latest-file claim was made.'}
        if($more -and $offset -ge 10000){_HTrace $operation 'hytale-project-history-limit';throw 'CurseForge file history exceeds the supported scan limit; no latest-file claim was made.'}
    }while($more -and @($page.data).Count)
    $rejected=@{unavailable=0;identity=0;format=0;prerelease=0;version=0}
    $eligible=@($files|Where-Object {
        # Count the first rejection only, preserving the existing predicate's short-circuit order.
        if($_.isAvailable -ne $true){$rejected.unavailable++;return $false}
        if($_.modId -ne $id -or $_.gameId -ne [int]$options.GameId){$rejected.identity++;return $false}
        if($_.fileName -notmatch '\.jar$'){$rejected.format++;return $false}
        if(-not ([int]$_.releaseType -eq 1 -or $profile.HytaleAllowPrereleaseMods)){$rejected.prerelease++;return $false}
        if(-not (-not $profile.HytaleGameVersion -or [string]$profile.HytaleGameVersion -in @($_.gameVersions))){$rejected.version++;return $false}
        return $true
    }|Sort-Object @{Expression={[datetime]$_.fileDate};Descending=$true},@{Expression={[long]$_.id};Descending=$true})
    _HTrace $operation 'hytale-project-files' $files.Count;_HTrace $operation 'hytale-project-pages' $pages
    foreach($reason in @('unavailable','identity','format','prerelease','version')){_HTrace $operation ('hytale-project-reject-'+$reason) $rejected[$reason]}
    _HTrace $operation 'hytale-project-eligible' $eligible.Count
    if(-not $eligible.Count){_HTrace $operation 'hytale-project-no-compatible-file';throw 'No available compatible Hytale mod JAR was found for this project.'}
    @{Project=$project;Latest=$eligible[0];Files=$eligible}
}
function _HMeta($info,$installedId=0,$hash=''){
    @{ProjectId=[int]$info.Project.id;ProjectName=[string]$info.Project.name;WebsiteUrl=[string]$info.Project.links.websiteUrl;FileId=$installedId;InstalledSha256=$hash;LatestKnownFileId=[int]$info.Latest.id;LatestKnownName=[string]$info.Latest.fileName;LatestDownloadUrl=[string]$info.Latest.downloadUrl;CheckError=''}
}
function _HVerifiedInstalled($path,$info,$operation=$null){
    _HTrace $operation 'hytale-installed-hash-start'
    $sha1=(Get-FileHash -LiteralPath $path -Algorithm SHA1 -ErrorAction Stop).Hash;$md5=$null
    foreach($file in $info.Files){foreach($hash in @($file.hashes)){
        if($hash.algo -eq 1 -and $hash.value -eq $sha1){_HTrace $operation 'hytale-installed-hash-verified';return [int]$file.id}
        if($hash.algo -eq 2){if(-not $md5){$md5=(Get-FileHash -LiteralPath $path -Algorithm MD5).Hash};if($hash.value -eq $md5){_HTrace $operation 'hytale-installed-hash-verified';return [int]$file.id}}
    }};_HTrace $operation 'hytale-installed-hash-unknown';0
}
function _HValidateModDownload($path,$file,[long]$bytes,$operation){
    if($file.fileLength -and $bytes -ne [long]$file.fileLength){_HTrace $operation 'hytale-mod-size-refused';throw 'Downloaded mod size does not match CurseForge.'}
    _HTrace $operation 'hytale-mod-size-accepted'
    $verified=0
    foreach($hash in @($file.hashes)){
        if($hash.algo -in @(1,2)){
            $algorithm=if($hash.algo -eq 1){'SHA1'}else{'MD5'}
            if((Get-FileHash -LiteralPath $path -Algorithm $algorithm).Hash -ne $hash.value){_HTrace $operation 'hytale-mod-hash-refused';throw 'Downloaded mod checksum does not match CurseForge.'}
            $verified++
        }
    }
    if(-not $verified){_HTrace $operation 'hytale-mod-hash-unsupported';throw 'CurseForge supplied no supported checksum; the installed mod was preserved.'}
    _HTrace $operation 'hytale-mod-hashes-accepted' $verified
    [Ecc.HytaleTransfers]::ValidateZip($path)
    _HTrace $operation 'hytale-mod-archive-accepted'
}
function _HReplaceMod($root,$source,$parameters,$newName,$metadata,$notes,$operation=$null){
    _HTrace $operation 'hytale-mod-replace-start'
    $old=_HModPath $root $parameters;$new=[Ecc.HytaleTransfers]::Child((Split-Path -Parent $old),(_HName $newName))
    if($new -ne $old -and [IO.File]::Exists($new)){_HTrace $operation 'hytale-mod-replace-refused';throw 'The updated filename already exists; no mod was replaced.'}
    $recovery=[Ecc.HytaleTransfers]::Child($root,('.ecc-mod-recovery-'+[guid]::NewGuid().ToString('N')))
    $saved=[Ecc.HytaleTransfers]::Child($recovery,'original.jar')
    $original=[Ecc.HytaleTransfers+ModChange]::new($old,$saved,$parameters.ConfirmedReviewHash)
    if(![IO.File]::Exists($saved)){throw 'The original mod is missing. Refresh before updating.'}
    $destination=if($new -eq $old){$original}else{[Ecc.HytaleTransfers+ModChange]::new($new,$null,$null)}
    $maps=@{}
    foreach($name in @('cf_mod_metadata.json','mod_notes.json')){
        $maps[$name]=[Ecc.HytaleTransfers+ModChange]::new([Ecc.HytaleTransfers]::Child($root,$name),[Ecc.HytaleTransfers]::Child($recovery,$name),$null)
        if($parameters.MapVersions){$maps[$name].CheckMap($parameters.MapVersions[$name])}
    }
    _HTrace $operation 'hytale-mod-recovery-ready'
    # Call returns describe this invocation; they do not certify readback, durability or UI refresh.
    $outcome=@{Id=[guid]::NewGuid().ToString('N');StartedUtc=[datetime]::UtcNow;EndedUtc=$null;ElapsedMs=$null;Phase='replacement';FailedPhase=$null;MutationAttempts=0;MutationReturns=0;RollbackAttempts=0;RollbackReturns=0;RollbackFailures=0;Rollback='not_requested'}
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try{
        $outcome.MutationAttempts++
        $destination.InstallJar($source,[Ecc.HytaleTransfers]::Child($recovery,'replacement.pending'));$outcome.MutationReturns++
        if($new -ne $old){$outcome.MutationAttempts++;$original.Retire();$outcome.MutationReturns++}
        $outcome.Phase='metadata';$outcome.MutationAttempts++;_HWrite $root 'cf_mod_metadata.json' $metadata $maps['cf_mod_metadata.json'];$outcome.MutationReturns++
        $outcome.Phase='notes';$outcome.MutationAttempts++;_HWrite $root 'mod_notes.json' $notes $maps['mod_notes.json'];$outcome.MutationReturns++
        $outcome.Phase='verify'
        foreach($change in $maps.Values){$change.VerifyInstalled()}
        $destination.VerifyInstalled()
        $outcome.Phase='returned'
        _HTrace $operation 'hytale-mod-replace-success'
    }catch{
        $primary=$_;$outcome.FailedPhase=$outcome.Phase;$outcome.Phase='rollback';$outcome.Rollback='unconfirmed'
        $recoveryErrors=[Collections.Generic.List[Exception]]::new()
        _HTrace $operation 'hytale-mod-rollback-start'
        # One failed recovery call must not skip the other independently owned recovery files.
        $changes=@($destination)
        if($new -ne $old){$changes+=$original}
        foreach($change in ($changes+@($maps.Values))){
            if(!$change.Changed){continue}
            try{$outcome.RollbackAttempts++;$change.Rollback();$outcome.RollbackReturns++}catch{$recoveryErrors.Add($_.Exception)}
        }
        $outcome.RollbackFailures=$recoveryErrors.Count
        $failure=$primary.Exception
        if($recoveryErrors.Count){
            _HTrace $operation 'hytale-mod-rollback-failed'
            $failure=[IO.IOException]::new("Mod replacement failed; recovery calls returned $($outcome.RollbackReturns)/$($outcome.RollbackAttempts). Inspect installed files and recovery files before retrying. Recovery files: $recovery",$primary.Exception)
        }else{$outcome.Rollback='calls_returned';_HTrace $operation 'hytale-mod-rollback-finished'}
        try{$failure.Data['Ecc.HytaleModOutcome']=$outcome;$failure.Data['Ecc.HytaleModPrimaryError']=$primary;$failure.Data['Ecc.HytaleModRollbackErrors']=$recoveryErrors.ToArray()}catch{}
        if($recoveryErrors.Count){throw $failure};throw $primary
    }finally{
        $outcome.EndedUtc=[datetime]::UtcNow;$outcome.ElapsedMs=$clock.Elapsed.TotalMilliseconds
    }
    # Keep the original JAR as a recovery copy rather than deleting it on an update.
    $recovery
}
function _InvokeHytaleActionCore {
    param([string]$Action,[hashtable]$Profile,[string]$Prefix,[hashtable]$Parameters=@{},[hashtable]$Api=@{},$Operation,$LogQueue)
    $downloadFailure={
        param($exception)
        while($exception){
            $receipt=$exception.Data['Ecc.HytaleDownloadOutcome']
            if($receipt){
                # Abort can return before the transport settles. Report the
                # current observation once, without polling or replaying it.
                $late=$receipt.Late
                if(($receipt.CleanupFailures -or ($late -and ($late.Status -in 'pending','unconfirmed' -or $late.Response -eq 'threw'))) -and $null -ne $LogQueue){
                    try{
                        $detail=if($late){" Late $($late.Stage) task=$($late.Status), response release=$($late.Response)."}else{''}
                        [void]$LogQueue.Enqueue("[WARN][Hytale] Download cleanup incomplete. Abort=$($receipt.Abort), partial file=$($receipt.Partial).$detail Inspect before retrying.")
                    }catch{}
                }
                return $receipt
            }
            $exception=$exception.InnerException
        }
    }
    $ErrorActionPreference='Stop';$root=_HRoot $Profile;$logs=[Collections.Generic.List[string]]::new();$data=@{};$message='';$success=$true
    [Ecc.HytaleTransfers]::Report($Operation,"Hytale: $Action")
    switch($Action){
        'Refresh' {$data.Snapshot=_HSnapshot $root $Profile $Prefix $Operation;$message='Hytale files and mods loaded.'}
        'Files' {return _HFiles $root $Profile}
        'DownloaderAuthStatus' {
            if($Profile.KnownGame -ne 'Hytale'){throw 'Downloader login inspection requires a Hytale profile.'}
            [Ecc.HytaleTransfers]::Report($Operation,'Inspecting saved downloader login without exposing credentials')
            $data.DownloaderLogin=_HDownloaderLoginStatus $root $Operation
            $message=$data.DownloaderLogin.Message+' Server authentication is separate.'
            $success=$data.DownloaderLogin.State -eq 'Present'
        }
        {$_ -in @('ServerAuthStatus','ServerAuthLogin','ServerAuthCancel')} {
            if($Profile.KnownGame -ne 'Hytale' -or [string]::IsNullOrWhiteSpace($Prefix)){throw 'Authentication requires an identified Hytale profile.'}
            if(-not (Get-ServerStatus -Prefix $Prefix).Running){throw 'Start this Hytale profile before using server authentication.'}
            $command=switch($Action){ServerAuthStatus{'/auth status'} ServerAuthLogin{'/auth login device'} ServerAuthCancel{'/auth cancel'}}
            [Ecc.HytaleTransfers]::Check($Operation)
            try{$sent=Invoke-ServerCommandText -Prefix $Prefix -Command $command -OperationContext $Operation}catch{
                $cancelled=$_.Exception.GetBaseException() -is [OperationCanceledException]
                $null=_HAuthOutcome manual_send $(if($cancelled){'cancelled'}else{'failed'}) $_
                if($cancelled){throw}
                throw 'Could not deliver the Hytale authentication command. Check the profile console transport.'
            }
            if(-not $sent.Success){$null=_HAuthOutcome manual_send unconfirmed;throw 'Hytale authentication command was not delivered. Check the profile console transport.'}
            _HTrace $Operation 'hytale-server-auth-submitted'
            $data=@{CommandSubmitted=$true;Authenticated=$null;OutcomeHealth=(_HAuthOutcome manual_send returned)}
            $message=switch($Action){
                ServerAuthLogin{'Device login requested. Open this profile log for the browser URL/code and final authentication result. This does not renew downloader credentials.'}
                ServerAuthCancel{'Authentication cancellation requested. Check this profile log for the server response.'}
                default{'Authentication status requested. Check this profile log for the server response; command delivery does not confirm authentication.'}
            }
        }
        {$_ -in @('DownloaderCommand','DownloaderVersion','DownloaderCheck','ServerCheck')} {
            $arguments=switch($Action){DownloaderVersion{'-version'} DownloaderCheck{'-check-update'} ServerCheck{'-print-version'} default{[string]$Parameters.Arguments}}
            if($Action -eq 'ServerCheck' -and $null -ne $Parameters.Prompt){
                $data=_HDeviceRun (_HDownloader $root $Profile) $arguments $root 960 $Operation $Parameters.Prompt
                $data.Output=$data.Version
            }else{$data=[Ecc.HytaleTransfers]::Run((_HDownloader $root $Profile),$arguments,$root,90,$Operation,$LogQueue)}
            if($data.ExitCode -ne 0){throw "Hytale downloader exited with code $($data.ExitCode). $($data.ErrorOutput)"}
            $message=if($Action -eq 'ServerCheck'){
                $version=_HVersion $data.Output;if(-not $version){throw 'Downloader did not return a recognizable server version.'}
                $receipt=_HRead $root '.ecc-hytale-installed.json';$installed='';$jar=[Ecc.HytaleTransfers]::Child($root,'HytaleServer.jar')
                if($receipt.Version -and $receipt.JarSha256 -and [IO.File]::Exists($jar) -and (Get-FileHash -LiteralPath $jar).Hash -eq $receipt.JarSha256){$installed=[string]$receipt.Version}
                $data.RemoteVersion=$version;$data.InstalledVersion=$installed;$data.DownloaderVersion=$version;$data.ZipVersion=$installed;$data.UpdateAvailable=if($installed){$installed -ne $version}else{$null}
                if($installed){if($data.UpdateAvailable){"Update available: installed $installed; available $version."}else{"Installed server is up to date: $installed."}}else{"Available server: $version. Installed version is unknown; a downloaded ZIP does not prove installation."}
            }else{[string]$data.Output};if(-not $message){$message='Downloader command completed.'}
        }
        'DownloaderReauthorize' {
            if($Profile.KnownGame -ne 'Hytale' -or -not $Parameters.ConfirmReset){throw 'Confirm downloader reauthorization for this Hytale profile first.'}
            _HTrace $Operation 'hytale-auth-reset-confirmed'
            $exe=_HDownloader $root $Profile
            if(-not [IO.File]::Exists($exe)){throw 'Hytale downloader is missing; install it before authentication.'}
            $credential=[Ecc.HytaleTransfers]::Child($root,'.hytale-downloader-credentials.json')
            $recovery=[Ecc.HytaleTransfers]::Child($root,('.ecc-downloader-credentials-'+[guid]::NewGuid().ToString('N')+'.recovery'))
            $saved=$false;$accepted=$false;$resetStarted=$false;$lease=$null

            try{
                [Ecc.HytaleTransfers]::Check($Operation)
                $lease=_HAcquireDownloaderLease $root $Operation
                if([IO.File]::Exists($credential)){[IO.File]::Move($credential,$recovery);$saved=$true;_HTrace $Operation 'hytale-auth-recovery-saved'}
                $resetStarted=$true
                _HTrace $Operation 'hytale-auth-downloader-attempt'
                $run=[Ecc.HytaleTransfers]::RunAuthentication($exe,$root,960,$Operation,$Parameters.Prompt)
                if($run.ExitCode -ne 0 -or -not $run.Version){throw 'Downloader authorization did not complete. Retry and finish its browser login.'}
                if(-not [IO.File]::Exists($credential)){throw 'Downloader did not save credentials; authorization was not accepted.'}
                $savedStatus=_HDownloaderLoginStatus $root $Operation
                if($savedStatus.State -ne 'Present'){throw 'Downloader saved invalid credentials or the credential file could not be read; previous credentials will be restored.'}
                _HTrace $Operation 'hytale-auth-credentials-accepted'
                $accepted=$true;$data=@{RemoteVersion=$run.Version;CredentialSaved=$true};$message='Downloader authorization completed and credentials saved. Server authentication is separate.'
            }finally{
                try{if($resetStarted -and -not $accepted){
                    _HTrace $Operation 'hytale-auth-restore-start'
                    if([IO.File]::Exists($credential)){
                        $failed=[Ecc.HytaleTransfers]::Child($root,('.ecc-downloader-credentials-'+[guid]::NewGuid().ToString('N')+'.failed'))
                        [IO.File]::Move($credential,$failed)
                    }
                    if($saved){[IO.File]::Move($recovery,$credential)}
                    _HTrace $Operation 'hytale-auth-restore-finished'
                }
                }finally{
                    try{if($Parameters.Prompt){$Parameters.Prompt.Clear();_HTrace $Operation 'hytale-auth-prompt-cleared'}}
                    finally{if($lease){$lease.Dispose();_HTrace $Operation 'hytale-lease-released'}}
                }
            }
        }
        'DownloaderUpdate' {
            if(-not [IO.Directory]::Exists($root)){throw 'Hytale server folder does not exist.'}
            $stageRoot=[Ecc.HytaleTransfers]::Child($root,('.ecc-downloader-'+[guid]::NewGuid().ToString('N')));[void][IO.Directory]::CreateDirectory($stageRoot)
            $zip=[Ecc.HytaleTransfers]::Child($stageRoot,'downloader.zip');$url=if($Parameters.DownloadUrl){$Parameters.DownloadUrl}else{'https://downloader.hytale.com/hytale-downloader.zip'}
            try{[void][Ecc.HytaleTransfers]::Download($url,$zip,$null,$Operation,60)}
            catch{[void](& $downloadFailure $_.Exception);throw}
            $stage=[Ecc.HytaleTransfers]::Child($stageRoot,'stage');$files=[Ecc.HytaleTransfers]::Stage($zip,$stage,$false,$Operation)
            [Ecc.HytaleTransfers]::Check($Operation)
            $exe=@($files|Where-Object {[IO.Path]::GetFileName($_) -eq 'hytale-downloader-windows-amd64.exe'})
            if($exe.Count -ne 1){throw 'Downloader archive does not contain exactly one Windows downloader.'}
            $verified=[Ecc.HytaleTransfers]::Run([Ecc.HytaleTransfers]::Child($stage,$exe[0]),'-version',$root,90,$Operation,$LogQueue)
            if($verified.ExitCode -ne 0 -or -not (_HVersion $verified.Output)){throw 'Downloaded downloader failed its version check; existing downloader was preserved.'}
            $destination=_HDownloader $root $Profile;$destinationRoot=Split-Path -Parent $destination;$leaf=Split-Path -Leaf $destination
            $flat=[Ecc.HytaleTransfers]::Child($stageRoot,'flat');[void][IO.Directory]::CreateDirectory($flat);[IO.File]::Copy([Ecc.HytaleTransfers]::Child($stage,$exe[0]),[Ecc.HytaleTransfers]::Child($flat,$leaf),$false)
            [Ecc.HytaleTransfers]::Check($Operation)
            $data=[Ecc.HytaleTransfers]::Apply($flat,$destinationRoot,@($leaf),[Ecc.HytaleTransfers]::Child($stageRoot,'backup'),$Operation);$data.DownloaderPath=$destination;$data.RecoveryPath=$stageRoot;$message='Downloader updated and original backed up.'
        }
        'ServerUpdate' {
            $stageRoot=[Ecc.HytaleTransfers]::Child($root,('.ecc-server-update-'+[guid]::NewGuid().ToString('N')));[void][IO.Directory]::CreateDirectory($stageRoot)
            $zip=[Ecc.HytaleTransfers]::Child($stageRoot,'package.zip');$exe=_HDownloader $root $Profile
            if($null -ne $Parameters.Prompt){
                $version=(_HDeviceRun $exe '-print-version' $root 960 $Operation $Parameters.Prompt).Version
            }else{
                $versionResult=[Ecc.HytaleTransfers]::Run($exe,'-print-version',$root,90,$Operation,$LogQueue);if($versionResult.ExitCode -ne 0){throw 'Could not read the available server version.'};$version=_HVersion $versionResult.Output
            }
            if(-not $version){throw 'Downloader did not return a recognizable server version.'}
            if($null -ne $Parameters.Prompt){
                $Parameters.Prompt.Clear()
                $download=_HDeviceRun $exe ('-download-path "'+$zip+'"') $root 1800 $Operation $Parameters.Prompt
            }else{$download=[Ecc.HytaleTransfers]::Run($exe,('-download-path "'+$zip+'"'),$root,1800,$Operation,$LogQueue)}
            if($download.ExitCode -ne 0){throw "Server download exited with code $($download.ExitCode)."}
            if(-not [IO.File]::Exists($zip)){throw 'Downloader completed without producing the requested new package; old ZIPs were not used.'}
            $stage=[Ecc.HytaleTransfers]::Child($stageRoot,'stage');$files=@([Ecc.HytaleTransfers]::Stage($zip,$stage,$true,$Operation)|Where-Object {-not [Ecc.HytaleTransfers]::Persistent($_)})
            # Honor a cancellation during final extraction before starting the shutdown/install sequence.
            [Ecc.HytaleTransfers]::Check($Operation)
            if($Parameters.DesktopBeforeApply -is [scriptblock]){
                & $Parameters.DesktopBeforeApply
                [Ecc.HytaleTransfers]::Check($Operation)
            }
            $wasRunning=[bool](Get-ServerStatus -Prefix $Prefix).Running
            if($wasRunning){
                [Ecc.HytaleTransfers]::Report($Operation,'Stopping Hytale before installing verified files')
                $stopped=Invoke-SafeShutdown -Prefix $Prefix -Quiet -SkipInGameAnnouncements
                if($stopped -eq $false){throw 'Hytale shutdown failed; no server files were replaced.'}
                $end=(Get-Date).AddSeconds(60);while([bool](Get-ServerStatus -Prefix $Prefix).Running){if((Get-Date) -ge $end){throw 'Hytale is still running; no server files were replaced.'};Start-Sleep -Milliseconds 250}
            }
            $receiptStage=[Ecc.HytaleTransfers]::Child($stage,'.ecc-hytale-installed.json')
            [Ecc.HytaleTransfers]::WriteAtomic($receiptStage,(@{Version=$version;JarSha256=(Get-FileHash -LiteralPath ([Ecc.HytaleTransfers]::Child($stage,'HytaleServer.jar'))).Hash;InstalledAtUtc=[datetime]::UtcNow.ToString('o')}|ConvertTo-Json))
            $files+=@('.ecc-hytale-installed.json');$data=[Ecc.HytaleTransfers]::Apply($stage,$root,$files,[Ecc.HytaleTransfers]::Child($stageRoot,'backup'),$Operation)
            $data.WasRunning=$wasRunning;$data.Restarted=$false;$data.RecoveryPath=$stageRoot;$data.DownloadedZip=$zip;$data.InstallRoot=$root
            if($wasRunning -and $Parameters.AutoRestart){
                [Ecc.HytaleTransfers]::Report($Operation,'Restarting Hytale after verified installation')
                try{$started=Start-GameServer -Prefix $Prefix;$data.Restarted=($started -eq $true -or $started -eq 'already_running')}catch{$data.RestartError=$_.Exception.Message}
                if(-not $data.Restarted){$success=$false;$message='Server files were installed, but Hytale restart failed. The original files are backed up.'}
            }
            if(-not $message){$message='Hytale server files installed; user data preserved.'}
        }
        'Search' {
            if(-not $Parameters.Query){throw 'Enter a CurseForge search term.'}
            $query=[uri]::EscapeDataString([string]$Parameters.Query)
            $response=_HApi $Api "mods/search?gameId=$($Api.GameId)&classId=$($Api.ClassId)&searchFilter=$query&pageSize=15" $Operation
            $data.Results=@($response.data|Where-Object {$_ -and $_.gameId -eq $Api.GameId});$message="$($data.Results.Count) projects found."
        }
        'Link' {
            $path=_HModPath $root $Parameters;$info=_HProject $Api ([int]$Parameters.ProjectId) $Profile $Operation
            $installed=_HVerifiedInstalled $path $info $Operation;$hash=if($installed){(Get-FileHash -LiteralPath $path).Hash}else{''}
            $map=_HRead $root 'cf_mod_metadata.json';$map[$Parameters.FileName]=_HMeta $info $installed $hash;_HWrite $root 'cf_mod_metadata.json' $map
            $message=if($installed){'Project linked; installed file identity verified.'}else{'Project linked; installed file identity remains unknown.'}
        }
        'CheckMods' {
            $map=_HRead $root 'cf_mod_metadata.json';$failures=[Collections.Generic.List[string]]::new();$keys=@($map.Keys)
            for($i=0;$i -lt $keys.Count;$i++){
                $key=$keys[$i];[Ecc.HytaleTransfers]::Report($Operation,"Checking linked mod $key",$i,$keys.Count)
                try{$info=_HProject $Api ([int]$map[$key].ProjectId) $Profile $Operation;$path=@([Ecc.HytaleTransfers]::Child($root,"mods/$key"),[Ecc.HytaleTransfers]::Child($root,"mods_disabled/$key"))|Where-Object {[IO.File]::Exists($_)}|Select-Object -First 1
                    if(-not $path){throw 'Linked mod is not installed.'};$installed=_HVerifiedInstalled $path $info $Operation;$hash=if($installed){(Get-FileHash -LiteralPath $path).Hash}else{''};$map[$key]=_HMeta $info $installed $hash
                }catch [OperationCanceledException]{throw}catch{
                    # The provider or a failed transport may echo request details.
                    # Persist only fixed public descriptions, never exception text.
                    $reason=switch($_.Exception.Message){
                        'CurseForge rejected the API credentials or access permission.' {'API access denied.'}
                        'CurseForge rate limit reached. Wait before retrying.' {'Rate limited. Retry later.'}
                        'Linked mod is not installed.' {'Linked mod is not installed.'}
                        default {'Unable to verify this project. Check its link and API access.'}
                    }
                    $map[$key].CheckError=$reason
                    $failures.Add("$key : $reason")
                }
            };_HWrite $root 'cf_mod_metadata.json' $map;$data.Failures=$failures.ToArray();$success=$failures.Count -eq 0;$message="Checked $($keys.Count) linked mods; $($failures.Count) checks failed.";$logs.AddRange([string[]]$failures.ToArray())
        }
        'UpdateMod' {
            $old=_HModPath $root $Parameters;$map=_HRead $root 'cf_mod_metadata.json';$meta=$map[$Parameters.FileName];if(-not $meta){throw 'Link this mod to a CurseForge project first.'}
            if($Parameters.ConfirmedProject -and [int]$meta.ProjectId -ne $Parameters.ConfirmedProject){throw 'Project link changed before download.'}
            $info=_HProject $Api ([int]$meta.ProjectId) $Profile $Operation;$file=$info.Latest;$newName=_HName ([string]$file.fileName)
            # An update can rename the JAR to a path reserved for local recovery.
            if($Parameters.ReservedMods -and $Parameters.ReservedMods.ContainsKey($newName)){
                throw 'The update name belongs to a managed mod. Review Existing mods or pack recovery before updating.'
            }
            $url=[string]$file.downloadUrl;if(-not $url){$url=[string](_HApi $Api "mods/$($meta.ProjectId)/files/$($file.id)/download-url" $Operation).data};if(-not $url){throw 'CurseForge does not permit downloading this file. Open its mod page.'}
            $temp=[Ecc.HytaleTransfers]::Child($root,('.ecc-mod-download-'+[guid]::NewGuid().ToString('N')+'.jar'))
            $update=@{Id=[guid]::NewGuid().ToString('N');StartedUtc=[datetime]::UtcNow;EndedUtc=$null;ElapsedMs=$null;Phase='download';FailedPhase=$null;DownloadAttempted=$false;DownloadReturned=$false;ValidationReturned=$false;ReplacementAttempted=$false;ReplacementReturned=$false;CleanupAttempted=$false;CleanupReturned=$false;Temporary='not_observed'}
            $updateClock=[Diagnostics.Stopwatch]::StartNew();$primary=$null;$cleanupError=$null
            try{
                $update.DownloadAttempted=$true
                $bytes=[Ecc.HytaleTransfers]::Download($url,$temp,$null,$Operation,60)
                $update.DownloadReturned=$true;$update.Phase='validation'
                _HValidateModDownload $temp $file $bytes $Operation
                [Ecc.HytaleTransfers]::Check($Operation)
                $Parameters.MapVersions=@{}
                $map=_HRead $root 'cf_mod_metadata.json' $Parameters.MapVersions
                if([int]$map[$Parameters.FileName].ProjectId -ne [int]$meta.ProjectId -or
                   ($Parameters.ConfirmedProject -and [IO.File]::GetLastWriteTimeUtc($old).Ticks -ne $Parameters.ConfirmedWriteTime)){
                    throw 'The selected mod or project changed during download. Refresh before updating.'
                }
                $update.ValidationReturned=$true;$update.Phase='prepare_maps'
                $notes=_HRead $root 'mod_notes.json' $Parameters.MapVersions;$newMeta=_HMeta $info ([int]$file.id) ((Get-FileHash -LiteralPath $temp).Hash)
                $null=$map.Remove($Parameters.FileName);$map[$newName]=$newMeta;if($notes.ContainsKey($Parameters.FileName)){$notes[$newName]=$notes[$Parameters.FileName];if($newName -ne $Parameters.FileName){$null=$notes.Remove($Parameters.FileName)}}
                $update.Phase='replacement';$update.ReplacementAttempted=$true
                $data.RecoveryPath=_HReplaceMod $root $temp $Parameters $newName $map $notes $Operation;$update.ReplacementReturned=$true;$message='Mod updated and verified; enabled state and notes preserved.'
            }catch{$primary=$_;$update.FailedPhase=$update.Phase}
            # Cleanup is independent of replacement. A returned copy is not undone by a locked temp.
            $transfer=if($primary -and !$update.DownloadReturned){& $downloadFailure $primary.Exception}
            try{
                # Only the transport knows whether CreateNew succeeded. A failed
                # delete is not permission for the manager to repeat it.
                if($transfer){$update.Temporary=$transfer.Partial;$update.DownloadOutcome=$transfer}
                elseif($update.DownloadReturned -and [IO.File]::Exists($temp)){$update.Temporary='observed';$update.CleanupAttempted=$true;[IO.File]::Delete($temp);$update.CleanupReturned=$true;$update.Temporary='delete_returned';_HTrace $Operation 'hytale-mod-temp-removed'}
            }catch{$cleanupError=$_;$update.Temporary='unconfirmed'}
            $update.EndedUtc=[datetime]::UtcNow;$update.ElapsedMs=$updateClock.Elapsed.TotalMilliseconds
            if($primary -or $cleanupError){
                $failure=if($primary){$primary.Exception}else{$cleanupError.Exception}
                if($cleanupError){
                    $context=if($update.ReplacementReturned){'Mod replacement returned, but temporary download cleanup failed. Inspect installed files and the retained download before repeating the update.'}else{'Mod update failed and temporary download cleanup also failed. Inspect retained files before repeating the update.'}
                    $failure=if($primary -and $primary.Exception -is [OperationCanceledException]){[OperationCanceledException]::new($context,$primary.Exception)}else{[IO.IOException]::new($context,$failure)}
                }
                try{$failure.Data['Ecc.HytaleModUpdate']=$update;if($primary){$failure.Data['Ecc.HytaleModUpdatePrimary']=$primary};if($cleanupError){$failure.Data['Ecc.HytaleModUpdateCleanup']=$cleanupError}}catch{}
                if($cleanupError){throw $failure};throw $primary
            }
            $data.ModUpdate=$update
        }
        'Add' {
            $sources=@($Parameters.Paths);if(-not $sources.Count){throw 'Choose mod files to add.'}
            $targets=@{};foreach($source in $sources){$name=_HName ([IO.Path]::GetFileName($source));[Ecc.HytaleTransfers]::ValidateZip($source);$target=[Ecc.HytaleTransfers]::Child($root,"mods/$name");if([IO.File]::Exists($target) -or $targets.ContainsKey($target)){throw "Mod $name already exists; no files were added."};$targets[$target]=$source}
            $added=[Collections.Generic.List[string]]::new()
            try{
                foreach($target in $targets.Keys){
                    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $target))
                    [IO.File]::Copy($targets[$target],$target,$false)
                    $added.Add($target)
                }
            }catch{
                $original=$_
                $rollback=@{CopiesReturned=$added.Count;DeleteReturned=0;DeleteUnconfirmed=0;CurrentCopy='unconfirmed'}
                $firstDelete=$null
                foreach($target in $added){
                    try{[IO.File]::Delete($target);$rollback.DeleteReturned++}
                    catch{$rollback.DeleteUnconfirmed++;if(!$firstDelete){$firstDelete=$_}}
                }
                try{
                    $original.Exception.Data['Ecc.HytaleAddOutcome']=$rollback
                    if($firstDelete){$original.Exception.Data['Ecc.HytaleAddCleanup']=$firstDelete}
                    if($firstDelete -and $null -ne $LogQueue){[void]$LogQueue.Enqueue('[WARN][Hytale] Mod copy rollback incomplete. Inspect the mod folder before retrying.')}
                }catch{}
                throw
            }
            $message="$($added.Count) mods added."
        }
        'Toggle' {$source=_HModPath $root $Parameters;$folder=if($Parameters.Status -eq 'Enabled'){'mods_disabled'}else{'mods'};$target=[Ecc.HytaleTransfers]::Child($root,"$folder/$($Parameters.FileName)");if([IO.File]::Exists($target)){throw 'The destination already contains this mod; no file was overwritten.'};[void][IO.Directory]::CreateDirectory((Split-Path -Parent $target));[IO.File]::Move($source,$target);$message='Mod enabled state changed.'}
        'Delete' {
            $path=_HModPath $root $Parameters;$recovery=[Ecc.HytaleTransfers]::Child($root,('.ecc-deleted-mod-'+[guid]::NewGuid().ToString('N')+'.jar'))
            if($Parameters.ConfirmedReviewHash){[Ecc.HytaleTransfers+ModChange]::MoveReviewed($path,$recovery,$Parameters.ConfirmedReviewHash)}
            else{[IO.File]::Move($path,$recovery)}
            # Keep notes/link metadata so restoring the original filename also restores its information.
            $data.RecoveryPath=$recovery;$message='Mod removed from its load folder; a recovery copy and notes were kept.'
        }
        'Notes' {$name=_HName ([string]$Parameters.FileName);$notes=_HRead $root 'mod_notes.json';$notes[$name]=[string]$Parameters.Text;_HWrite $root 'mod_notes.json' $notes;$message='Mod notes saved.'}
        'Conflicts' {$snapshot=_HSnapshot $root $Profile $Prefix $Operation;$groups=@($snapshot.Rows|Where-Object Status -eq Enabled|Group-Object {($_.DisplayName -replace '[^a-zA-Z0-9]','').ToLowerInvariant()}|Where-Object Count -gt 1);$data.Conflicts=@($groups|ForEach-Object {($_.Group.FileName -join '; ')});$message=if($groups.Count){'Potential duplicate enabled mods: '+($data.Conflicts -join '; ')}else{'No obvious duplicate enabled mods found. This does not validate runtime compatibility.'}}
        'Configs' {$name=([string]$Parameters.DisplayName -replace '[^a-zA-Z0-9]','').ToLowerInvariant();if(-not $name){throw 'Select a mod to browse its configuration.'};foreach($folder in @('mods','mods_disabled','config','configs')){$path=[Ecc.HytaleTransfers]::Child($root,$folder);if([IO.Directory]::Exists($path)){$match=Get-ChildItem -LiteralPath $path -Directory -ErrorAction Stop|Where-Object {(($_.Name -replace '[^a-zA-Z0-9]','').ToLowerInvariant()).Contains($name)}|Select-Object -First 1;if($match){$data.Path=$match.FullName;break}}};if(-not $data.Path){throw 'No likely configuration folder was found for this mod.'};$message='Configuration folder found.'}
        default {throw "Unknown Hytale action: $Action"}
    }
    if($Action -in @('Link','CheckMods','UpdateMod','Add','Toggle','Delete','Notes')){
        # Action-step return and refreshed view are separate facts. Never replay a mutation here.
        $refresh=@{Id=[guid]::NewGuid().ToString('N');Action=$Action;ActionStepReturned=$true;ActionReportedSuccess=[bool]$success;SnapshotAttempted=$true;SnapshotReturned=$false;StartedUtc=[datetime]::UtcNow;EndedUtc=$null;ElapsedMs=$null}
        $refreshClock=[Diagnostics.Stopwatch]::StartNew()
        try{$data.Snapshot=_HSnapshot $root $Profile $Prefix $Operation;$refresh.SnapshotReturned=$true}
        catch{
            $primary=$_
            $context='The Hytale action step returned, but refreshing the manager view failed. Changes may already be saved; inspect files before repeating the action.'
            $failure=if($primary.Exception -is [OperationCanceledException]){[OperationCanceledException]::new($context,$primary.Exception)}else{[IO.IOException]::new($context,$primary.Exception)}
            try{$failure.Data['Ecc.HytaleActionRefresh']=$refresh;$failure.Data['Ecc.HytaleSnapshotError']=$primary}catch{}
            throw $failure
        }finally{$refresh.EndedUtc=[datetime]::UtcNow;$refresh.ElapsedMs=$refreshClock.Elapsed.TotalMilliseconds}
        $data.ActionRefresh=$refresh
    }
    @{Success=$success;Message=$message;Data=$data;Logs=$logs.ToArray()}
}
function Invoke-EccHytaleAction {
    param([string]$Action,[hashtable]$Profile,[string]$Prefix,[hashtable]$Parameters=@{},[hashtable]$Api=@{},$Operation,$LogQueue)
    $span=[Ecc.Diagnostics]::Begin("Hytale:$Action",'HytaleManagement.psm1:239',$null)
    $lease=$null
    $actionClock=[Diagnostics.Stopwatch]::StartNew()
    _HTrace $Operation 'hytale-action-start'
    _HTrace $Operation ('hytale-action-'+([string]$Action).ToLowerInvariant())
    try{
        if($Action -in @('DownloaderAuthStatus','DownloaderCommand','DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','ServerUpdate')){$lease=_HAcquireDownloaderLease (_HRoot $Profile) $Operation}
        $result=_InvokeHytaleActionCore @PSBoundParameters
        _HTrace $Operation $(if($result -and $result.Success){'hytale-action-success'}else{'hytale-action-failed'})
        [Ecc.Diagnostics]::ResultObject($span,$result)
        $result
    }catch{
        _HTrace $Operation $(if(($Operation -and $Operation.IsCancellationRequested) -or $_.Exception -is [OperationCanceledException]){'hytale-action-cancelled'}else{'hytale-action-threw'})
        [Ecc.Diagnostics]::Error($span,$_.Exception.GetType().FullName,$_.FullyQualifiedErrorId);throw
    }finally{
        try{if($lease){$lease.Dispose();_HTrace $Operation 'hytale-lease-released'}}
        finally{_HTrace $Operation 'hytale-action-ms' $actionClock.ElapsedMilliseconds;[Ecc.Diagnostics]::End($span)}
    }
}
function New-EccHytaleForwardingHealth {
    return @{Id=[guid]::NewGuid().ToString('N');Attempts=0L;Returned=0L;Failed=0L;SourceFailures=0L;Unavailable=0L;Blank=0L;TruncatedLines=0L;TruncatedChars=0L;Drained=0L;Passes=0L;CoalescedPasses=0L;IssuePublicationAttempted=$false;Last=$null}
}
function Complete-EccHytaleForwardingPass {
    param([hashtable]$Health,[ValidateSet('result','tick','dispose','discard')][string]$Phase,
        [Nullable[long]]$Remaining,[bool]$Terminal=$false)
    if(-not $Health){return}
    try{
        [Threading.Monitor]::Enter($Health.SyncRoot)
        try{
            $Health.Passes++
            $issues=$Health.Failed+$Health.SourceFailures+$Health.Unavailable+$Health.TruncatedLines
            $publish=$Terminal -or $Phase -eq 'result' -or ($issues -gt 0 -and -not $Health.IssuePublicationAttempted)
            if(-not $publish){$Health.CoalescedPasses++}
            if($issues -gt 0 -and $publish){$Health.IssuePublicationAttempted=$true}
            $row=@{forwardingId=$Health.Id;phase=$Phase;terminal=$Terminal;remainingLines=$Remaining;
                attempts=$Health.Attempts;enqueueReturns=$Health.Returned;enqueueFailures=$Health.Failed;sourceFailures=$Health.SourceFailures;unavailable=$Health.Unavailable;blank=$Health.Blank;
                truncatedLines=$Health.TruncatedLines;truncatedChars=$Health.TruncatedChars;drainedLines=$Health.Drained;passes=$Health.Passes;coalescedPasses=$Health.CoalescedPasses;
                coverage=$(if($issues -gt 0 -or ($null -ne $Remaining -and $Remaining -gt 0)){'partial'}elseif($null -eq $Remaining){'unknown'}else{'forward_calls_returned'});
                producerState='not_assessed';deliveryVerified=$false}
            $Health.Last=$row
        }finally{[Threading.Monitor]::Exit($Health.SyncRoot)}
        if($publish -and ('Ecc.Diagnostics' -as [type])){[Ecc.Diagnostics]::HytaleForwardingHealth($row)}
    }catch{}
}
function Write-EccHytaleManagerLog {
    param([hashtable]$SharedState,[string]$Prefix,[string]$Line,[hashtable]$ForwardingHealth)
    # Supplied health is owned by the existing GUI callbacks, never the worker.
    if($ForwardingHealth){$ForwardingHealth.Attempts++}
    if([string]::IsNullOrWhiteSpace($Line)){if($ForwardingHealth){$ForwardingHealth.Blank++};return}
    if(-not $SharedState.LogQueue){if($ForwardingHealth){$ForwardingHealth.Unavailable++};return}
    $level=if($Line -match '^\[(ERROR|Failed|Faulted|stderr)\]'){'ERROR'}elseif($Line -match '^\[(WARN|Cancelled)\]'){'WARN'}else{'INFO'}
    $lineText=$Line.Replace("`r",' ').Replace("`n",' ')
    if($lineText.Length -gt 4096){
        if($ForwardingHealth){$ForwardingHealth.TruncatedLines++;$ForwardingHealth.TruncatedChars+=$lineText.Length-4096}
        $lineText=$lineText.Substring(0,4096)+' [line truncated]'
    }
    try{$SharedState.LogQueue.Enqueue("[$level][HytaleManager][$Prefix] $lineText");if($ForwardingHealth){$ForwardingHealth.Returned++}}
    catch{if($ForwardingHealth){$ForwardingHealth.Failed++};throw}
}
function Write-EccHytaleResultLogs {
    param($Result,[hashtable]$SharedState,[string]$Prefix,[hashtable]$Health)
    if($null -eq $Result){return}
    $remaining=$null
    $failuresBefore=if($Health){$Health.Failed}else{0}
    try{
        $source=$Result.Logs
        if($null -eq $source){return} # Absent/unavailable is not a verified empty collection.
        $rows=@($source|Where-Object {$null -ne $_});$remaining=[long]$rows.Count
        foreach($line in $rows){$remaining--;Write-EccHytaleManagerLog $SharedState $Prefix ([string]$line) $Health}
    }catch{if($Health -and $Health.Failed -eq $failuresBefore){$Health.SourceFailures++};throw}
    finally{Complete-EccHytaleForwardingPass $Health result $remaining}
}
function Drain-EccHytaleOutput {
    param($Queue,[hashtable]$SharedState,[string]$Prefix,[hashtable]$Health,
        [ValidateRange(1,4096)][int]$Limit=64,[ValidateSet('tick','dispose','discard')][string]$Phase='tick')
    $count=0;$remaining=$null
    try{
        if($null -ne $Queue -and -not [object]::ReferenceEquals($Queue,$SharedState.LogQueue)){
            $line=''
            while($count -lt $Limit -and $Queue.TryDequeue([ref]$line)){
                $count++;if($Health){$Health.Drained++}
                Write-EccHytaleManagerLog $SharedState $Prefix $line $Health
            }
            $remaining=[long]$Queue.Count
        }
    }finally{
        if($null -ne $Queue -and -not [object]::ReferenceEquals($Queue,$SharedState.LogQueue)){$remaining=[long]$Queue.Count}
        if($count -gt 0 -or $Phase -ne 'tick'){Complete-EccHytaleForwardingPass $Health $Phase $remaining ($Phase -ne 'tick')}
    }
}

function Start-EccHytaleWork {
    param([string]$Action,[hashtable]$Profile,[string]$Prefix,[hashtable]$SharedState,[hashtable]$Parameters=@{},[hashtable]$Api=@{},[Windows.Forms.Form]$Owner,[scriptblock]$OnCompleted,[Collections.Concurrent.ConcurrentQueue[string]]$LogQueue,[string]$ModulesDir=$PSScriptRoot,[hashtable]$ForwardingHealth)
    $canCancel=$Action -in @('DownloaderAuthStatus','DownloaderReauthorize','Refresh','Files','DownloaderVersion','DownloaderCheck','ServerCheck','Search','Configs','Conflicts')
    $worker={param($Operation,$Arguments)
        Import-Module (Join-Path $Arguments.ModulesDir 'ServerManager.psm1')
        Initialize-ServerManager -SharedState $Arguments.SharedState
        Import-Module (Join-Path $Arguments.ModulesDir 'HytaleManagement.psm1')
        Invoke-EccHytaleAction -Action $Arguments.Action -Profile $Arguments.Profile -Prefix $Arguments.Prefix -Parameters $Arguments.Parameters -Api $Arguments.Api -Operation $Operation -LogQueue $Arguments.LogQueue
    }
    $key=if($Action -eq 'Search'){"hytale-search:$($Owner.GetHashCode())"}else{'server:'+$Prefix.ToUpperInvariant()}
    $terminalLog=Get-Command Write-EccHytaleManagerLog
    $terminalDrain=Get-Command Drain-EccHytaleOutput
    if(-not $ForwardingHealth){$ForwardingHealth=New-EccHytaleForwardingHealth}
    $discarded={param($snapshot)
        & $terminalDrain $LogQueue $SharedState $Prefix $ForwardingHealth 4096 discard
        & $terminalLog $SharedState $Prefix ("[$($snapshot.State)] $Action - $($snapshot.Message)")
    }.GetNewClosure()
    Start-EccOperation -Name "Hytale $Action - $($Profile.GameName)" -ResourceKey $key -Worker $worker -Arguments @{ModulesDir=$ModulesDir;SharedState=$SharedState;Profile=$Profile.Clone();Prefix=$Prefix;Parameters=$Parameters;Api=$Api;Action=$Action;LogQueue=$LogQueue} -CanCancel:$canCancel -Owner $Owner -OnCompleted $OnCompleted -OnDiscarded $discarded
}
Export-ModuleMember -Function Invoke-EccHytaleAction,Start-EccHytaleWork,Write-EccHytaleManagerLog,New-EccHytaleForwardingHealth,Complete-EccHytaleForwardingPass,Write-EccHytaleResultLogs,Drain-EccHytaleOutput

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.HytaleManagement' $script:eccImportClock $false}
