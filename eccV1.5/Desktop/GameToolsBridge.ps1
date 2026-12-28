[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root)
# Single-use desktop worker. The UI supplies a saved identity, never a path,
# executable, downloader URL or arbitrary PowerShell action.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
$script:toolReason=$null
$script:toolExit=$null
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
$clock=[Diagnostics.Stopwatch]::StartNew()
function Refuse([string]$reason){throw [IO.InvalidDataException]::new($reason)}
function Local([string]$candidate){
    $candidate=[Environment]::ExpandEnvironmentVariables($candidate)
    if($candidate -notmatch '^[a-z]:[\\/]' -or $candidate.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($candidate.Substring(0,1)).DriveType -ne 'Fixed'){Refuse 'Choose a saved folder on a local fixed drive.'}
    $full=[IO.Path]::GetFullPath($candidate).TrimEnd('\','/')
    if($full.Length -le 3){Refuse 'Choose a specific game folder.'}
    $current=$full.Substring(0,3)
    foreach($part in $full.Substring(3).Split('\')){
        $current=[IO.Path]::Combine($current,$part)
        try{$flags=[IO.File]::GetAttributes($current)}
        catch [IO.FileNotFoundException]{break}
        catch [IO.DirectoryNotFoundException]{break}
        if($flags -band [IO.FileAttributes]::ReparsePoint){Refuse 'Game tools cannot follow links or junctions.'}
    }
    $full
}
function Lookup {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $found=$null
    foreach($item in [IO.DirectoryInfo]::new($profiles).EnumerateFiles('*.json')){
        if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        $source=[Ecc.ConfigFiles]::Read($item.FullName,$null)
        $obj=ConvertFrom-Json -InputObject $source.Text
        if($obj.Prefix -ne $prefix){continue}
        if($found -or $source.Hash -cne $request.profileRevision){Refuse 'Profile changed. Reload ECC before using game tools.'}
        $found=@{profile=(ConvertTo-Hashtable $obj);name=$item.Name;hash=$source.Hash}
    }
    if(!$found){Refuse 'The saved game profile no longer exists.'}
    $found

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Lookup' $eccSpan $eccFailed}
    }
}
function FileId($entry){
    [Ecc.ConfigFiles]::Hash($utf8.GetBytes($entry.FullName+'|'+$entry.LastWriteTimeUtc.Ticks))
}
# Review only requested targets on the game worker, inside the existing
# Hytale or Invoke-SptMods diagnostic span.
function Get-ReviewedModContent([string]$path,[string]$expected=''){
    $rootPath=Local $path
    $sha=[Security.Cryptography.SHA256]::Create()
    try{
        $pending=[Collections.Generic.Stack[string]]::new()
        $pending.Push($rootPath)
        $rows=[Collections.Generic.List[string]]::new()
        while($pending.Count){
            $next=$pending.Pop()
            $flags=[IO.File]::GetAttributes($next)
            if($flags -band [IO.FileAttributes]::ReparsePoint){Refuse 'The reviewed mod contains a link. Review its files manually.'}
            $relative=$next.Substring($rootPath.Length)
            if($flags -band [IO.FileAttributes]::Directory){
                $rows.Add("D|$relative")
                foreach($child in [IO.Directory]::EnumerateFileSystemEntries($next)){
                    if($pending.Count+$rows.Count -ge 4096){Refuse 'The selected mod exceeds the delegated file review limit. Use the mod manager.'}
                    $pending.Push($child)
                }
            }else{
                $stream=[IO.File]::OpenRead($next)
                try{
                    $script:reviewBytes+=$stream.Length
                    if($script:reviewBytes -gt 1GB){Refuse 'The selected page exceeds the delegated review limit of 1 GiB. Use the mod manager.'}
                    $rows.Add("F|$relative|"+[BitConverter]::ToString($sha.ComputeHash($stream)))
                }finally{$stream.Dispose()}
            }
        }
        $rows.Sort([StringComparer]::Ordinal)
        $digest=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($rows -join "`n")))).Replace('-','')
        if($expected -and $digest -cne $expected){Refuse 'Mod contents changed after review. No toggle was sent. Refresh the installed list and review the mod again.'}
        return $digest
    }finally{$sha.Dispose()}
}
function AddListing([string]$path,[string]$kind,[string]$pattern,[int]$depth=0){
    $path=Local $path
    if(![IO.Directory]::Exists($path) -or $seen[$path]){return}
    $seen[$path]=$true
    if($seen.Count -gt 2500){Refuse 'Too many subfolders. Narrow the configured game folder.'}
    foreach($entry in [IO.DirectoryInfo]::new($path).EnumerateFileSystemInfos()){
        if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
        if($entry -is [IO.DirectoryInfo]){
            if($depth -gt 0){AddListing $entry.FullName $kind $pattern ($depth-1)}
            continue
        }
        if($entry.Name -notmatch $pattern){continue}
        if($result.files.Count -ge 1000){Refuse 'Too many files. Narrow the configured game folder.'}
        $label=if($kind -eq 'mod'){$entry.Directory.Name}else{$entry.Name}
        $result.files.Add(@{kind=$kind;fileId=(FileId $entry);name=$label;size=$entry.Length;folder=$entry.DirectoryName})
    }
}
function Fika {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $detection=Get-EccFikaInstallation $profile
    if($operation -eq 'FikaPreference'){
        if($request.enabled -isnot [bool]){Refuse 'Select the Fika auto-start preference.'}
        if($request.enabled -and $detection.Status -ne 'Detected'){Refuse 'Install FikaHeadlessManager.exe in the SPT folder first.'}
        Set-EccFikaManualChoice $profile $request.enabled
        $guard=[IO.File]::Open((Local "$profiles\.ecc-create.lock"),'OpenOrCreate','ReadWrite','None')
        try{
            $stage=[IO.Directory]::CreateDirectory("$profiles\.ecc-profile-stage-$([guid]::NewGuid().ToString('N'))")
            try{
                $file=Save-GameProfile -Profile $profile -ProfilesDir $stage.FullName
                $saved=[Ecc.ConfigFiles]::Save($profiles,$stored.name,[IO.File]::ReadAllText($file),$stored.hash,65001,$true,$null)
                $result.profileRevision=$saved.Hash
            }finally{
                if($file -and [IO.Path]::GetDirectoryName($file) -eq $stage.FullName){[IO.File]::Delete($file)}
                $stage.Delete()
            }
        }finally{$guard.Dispose()}
        $result.message='Fika auto-start preference saved.'
    }else{$result.message=$detection.Message}
    $result.fika=@{installed=($detection.Status -eq 'Detected');path=$detection.Path;enabled=[bool]$profile.EnableFikaHeadlessManager}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Fika' $eccSpan $eccFailed}
    }
}
function CurseForgeOptions([switch]$Optional) {
    $key=$request.desktopApiKey
    if(!$key){$key=$profile.CurseForgeApiKey}
    if(!$key){
        $settings=Local "$Root\Config\Settings.json"
        if([IO.File]::Exists($settings)){
            $key=(ConvertFrom-Json -InputObject ([Ecc.ConfigFiles]::Read($settings,$null)).Text).CurseForgeApiKey
        }
    }
    if($key -isnot [string] -or $key -notmatch '\A[!-~]{1,512}\z'){
        if($Optional){return $null}
        # Distinguish missing local setup from an HTTP rejection. No provider
        # call was made here, and the credential must never enter the reply.
        $script:toolReason='tool.curseKey'
        Refuse 'Set a valid CurseForge API key on the host under Settings > CurseForge. Then retry this action.'
    }
    @{ApiBase='https://api.curseforge.com/v1';GameId=70216;ClassId=9137;ApiKey=$key}
}
function HAction($name,$options=@{}){
    $api=@{}
    if($name -in 'Search','Link','CheckMods','UpdateMod'){$api=CurseForgeOptions}
    $device=$name -in 'ServerCheck','ServerUpdate'
    if($device){
        if(!('DesktopDevicePrompt' -as [type])){Initialize-HytaleWorker}
        $options.Prompt=[DesktopDevicePrompt]::new()
    }
    $renewed=$false
    while($true){
    try{
        if($jobState){$jobState.ThrowIfCancellationRequested()}
        if($jobState -and $name -in 'DownloaderReauthorize','DownloaderVersion','DownloaderCheck','DownloaderUpdate'){
            $jobState.Report($(if($name -eq 'DownloaderReauthorize'){'Checking downloader login'}else{'Checking downloader version'}),-1,0)
        }
        return Invoke-EccHytaleAction -Action $name -Profile $profile -Prefix $prefix -Parameters $options -Operation $jobState -Api $api
    }catch{
        $ex=$_.Exception
        $cause=$ex.GetBaseException()
        if($device -and $cause.Data['Ecc.DownloaderFailure']){
            $exitCode=[int]$cause.Data['Ecc.DownloaderExit']
            # Only credential rejection before extraction may start a fresh login.
            # A failed renewal restores the old file. Never replay an apply step.
            if(!$request.maintenance -and !$renewed -and $cause.Data['Ecc.DownloaderFailure'] -eq 'refresh'){
                $renewed=$true
                [void](HAuthorize)
                $options.Prompt=[DesktopDevicePrompt]::new()
                continue
            }
            # Carry the provider step and numeric exit separately from any
            # downloader output, which may include an active approval code.
            $script:toolExit=$exitCode
            switch($cause.Data['Ecc.DownloaderFailure']){
                version {$script:toolReason='tool.version';Refuse 'No server version was recognized. Update the downloader and check again.'}
                network {$script:toolReason='tool.network';Refuse "Downloader network failure (exit $exitCode). Check connectivity and system time, then retry."}
                storage {$script:toolReason='tool.storage';Refuse "Downloader storage failure (exit $exitCode). Check free space and game folder write access."}
                {$_ -in 'authentication','refresh'} {$script:toolReason='tool.login';Refuse "Downloader login was rejected (exit $exitCode). Renew the downloader login and verify account access."}
                default {$script:toolReason='tool.exit';Refuse "Downloader exited with code $exitCode. Check downloader version, saved login and network access."}
            }
        }
        if($device -and $cause -is [TimeoutException]){Refuse 'Downloader timed out. Retry and complete any browser approval before it expires.'}
        if($device -and $cause -is [ComponentModel.Win32Exception]){Refuse 'Windows could not start the downloader. Check its path and executable permissions.'}
        while($ex){
            if($ex.Data['Ecc.HytaleModUpdate'].ReplacementReturned){
                Refuse 'Mod replacement completed but cleanup failed. Inspect recovery files and refresh before retrying.'
            }
            if($ex.Data['Ecc.HytaleActionRefresh']){Refuse 'Action returned but refresh failed. Inspect files before repeating any change.'}
            $rollback=$ex.Data['Ecc.HytaleAddOutcome']
            if($rollback){Refuse "Copy interrupted. Removed $($rollback.DeleteReturned) of $($rollback.CopiesReturned) completed copies. Inspect the interrupted file before retrying."}
            $ex=$ex.InnerException
        }
        if($jobState -and $jobState.IsCancellationRequested){Refuse 'Hytale cancellation requested. Check files before retrying.'}
        if($name -eq 'UpdateMod'){Refuse 'CurseForge update failed. Inspect the installed file and recovery copies before retrying. Check download permissions and file integrity.'}
        if($api.Count){Refuse "CurseForge $name failed. Check API access, project ID and network availability."}
        if($name -eq 'Configs'){Refuse 'No likely configuration folder was accessible for this mod.'}
        if($name -eq 'Add'){Refuse 'Check for duplicate names, unreadable files or malformed JARs.'}
        if($name -eq 'Toggle'){Refuse 'Mod could not be moved. Check destination collisions and permissions.'}
        if($name -eq 'DownloaderReauthorize'){Refuse 'Downloader login expired, was denied or interrupted. Check saved login before retrying.'}
        Refuse "Hytale $name failed. Check file access, downloader availability and credentials."
    }
    }
}
function Initialize-HytaleWorker {
    Add-Type -TypeDefinition @'
using System;
using System.Collections;
using System.Web.Script.Serialization;
public sealed class DesktopHytaleJob : IDisposable {
    readonly System.Threading.EventWaitHandle cancel;
    public DesktopHytaleJob(string job){cancel=System.Threading.EventWaitHandle.OpenExisting(@"Local\ECC-Hytale-"+Guid.Parse(job).ToString());}
    public void Dispose(){cancel.Dispose();}
    public bool IsCancellationRequested {get{return cancel.WaitOne(0);}}
    public void ThrowIfCancellationRequested(){if(IsCancellationRequested)throw new OperationCanceledException();}
    public void TraceDecision(string decision,long count){}
    string previous="";
    DateTime emitted;
    // Forward only fixed labels and numeric progress. Downloader text can include secrets.
    public void Report(string stage,long current,long total){
        switch(stage){
            case "Checking downloader login":case "Downloader login confirmed":case "Checking server version":
            case "Downloading server package":case "Checking downloader version":case "Downloader progress":
            case "Starting Hytale downloader":case "Extracting verified package":case "Installing verified files":
            case "Verified files installed":case "Reading installed mods":case "Reading Hytale mod metadata":break;
            default:
                if(stage.StartsWith("Checking linked mod ",StringComparison.Ordinal))stage="Checking linked mods";
                else if(stage.StartsWith("Downloading ",StringComparison.Ordinal))stage="Downloading package";
                else {
                    var match=System.Text.RegularExpressions.Regex.Match(stage,@"(?<!\d)(100|[0-9]{1,2})(?:\.\d+)?%");
                    if(!match.Success)return;
                    current=Int64.Parse(match.Groups[1].Value);total=100;stage="Downloader progress";
                }
                break;
        }
        if(previous==stage && current!=total && (DateTime.UtcNow-emitted).TotalMilliseconds<500)return;
        previous=stage;emitted=DateTime.UtcNow;
        Console.WriteLine("ECC-STAGE:"+stage+(total>0?" "+current+"/"+total:""));
        Console.Out.Flush();
    }
}
public sealed class DesktopDevicePrompt:Hashtable {
    public override void Clear(){base.Clear();sent=false;}
    public override object this[object key] {
        get{return base[key];}
        set{
            base[key]=value;
            if(base["Url"]==null)return;
            var url=base["Url"].ToString();
            var code=base["Code"] as string;
            var query=url.IndexOf("?user_code=",StringComparison.Ordinal);
            if(String.IsNullOrEmpty(code) && query>=0)code=url.Substring(query+11);
            if(String.IsNullOrEmpty(code) || code.Length<4 || code.Length>32 || sent)return;
            sent=true;
            var data=new {url=url,code=code};
            Console.WriteLine("ECC-AUTH:"+new JavaScriptSerializer().Serialize(data));
            Console.Out.Flush();
        }
    }
    private bool sent;
}
'@ -ReferencedAssemblies System.Web.Extensions
}
function HAuthorize {
    if(!('DesktopDevicePrompt' -as [type])){Initialize-HytaleWorker}
    $auth=HAction DownloaderReauthorize @{ConfirmReset=$true;Prompt=[DesktopDevicePrompt]::new()}
    if(!$auth.Success){Refuse 'Downloader authorization failed. Retry the device login.'}
    $auth
}
function Confirm-MaintenanceInstall([string]$folder){
    $receipt=Local "$folder\.ecc-hytale-installed.json"
    $jar=Local "$folder\HytaleServer.jar"
    $assets=Local "$folder\Assets.zip"
    if([IO.FileInfo]::new($receipt).Length -gt 64KB -or [IO.FileInfo]::new($assets).Length -le 0 -or
       [IO.FileInfo]::new($jar).Length -le 0){
        Refuse 'Hytale receipt or asset verification failed. Check the installed files before restarting.'
    }
    $installed=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($receipt))
    if($installed.Version -isnot [string] -or [string]::IsNullOrWhiteSpace($installed.Version) -or
       $installed.JarSha256 -isnot [string] -or $installed.JarSha256 -notmatch '\A[A-F0-9]{64}\z' -or
       $installed.JarSha256 -ne (Get-FileHash -LiteralPath $jar -Algorithm SHA256).Hash){
        Refuse 'Installed Hytale server verification failed. Check the game files before restarting.'
    }
}
function Hytale {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    $reviewLease=$null
    try {

    if($request.job){
        Initialize-HytaleWorker
        $jobState=[DesktopHytaleJob]::new($request.job)
    }
    $hyModule=Import-Module (Join-Path $modules HytaleManagement.psm1) -PassThru -DisableNameChecking
    foreach($child in 'HytaleServer.jar','Assets.zip','hytale-downloader-windows-amd64.exe','mods','mods_disabled','cf_mod_metadata.json','mod_notes.json','.hytale-downloader-credentials.json','.ecc-hytale-installed.json','.ecc-downloader-auth.lock'){
        [void](Local "$folder\$child")
    }
    if($operation -eq 'Hytale' -and $request.op -eq 'SaveDownloader'){
        $profile.DownloaderPath=if($request.downloader){Local $request.downloader}else{''}
    }
    if($profile.DownloaderPath){
        $profile.DownloaderPath=Local $profile.DownloaderPath
        if([IO.Path]::GetFileName($profile.DownloaderPath) -ne 'hytale-downloader-windows-amd64.exe'){Refuse 'Select the Windows Hytale downloader in the saved profile.'}
    }
    $response=$null
    if($operation -eq 'Hytale'){
        $op=[string]$request.op
        if($op -notin 'Files','DownloaderAuthStatus','DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','ServerUpdate','DownloaderReauthorize','Conflicts','Toggle','Notes','Add','Delete','Configs','OpenSelected','Folder','ModFolder','SaveDownloader','Search','Link','CheckMods','UpdateMod','MoreMods','ModPage'){Refuse 'Choose a supported Hytale action.'}
        if($op -in 'DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','ServerUpdate','DownloaderReauthorize','SaveDownloader'){
            $exe=if($profile.DownloaderPath){$profile.DownloaderPath}else{"$folder\hytale-downloader-windows-amd64.exe"}
            if(![IO.Directory]::Exists([IO.Path]::GetDirectoryName($exe))){Refuse 'The downloader folder is missing or inaccessible.'}
            if($op -notin 'SaveDownloader','DownloaderUpdate' -and ![IO.File]::Exists($exe)){Refuse 'Install the downloader first.'}
            try{$exeLease=[IO.File]::Open((Local "$exe.ecc.lock"),'OpenOrCreate','ReadWrite','None')}
            catch{Refuse 'The downloader is busy or its folder cannot be written.'}
        }
        # The agent review is tied to these executable bytes. Keep the file
        # read-only until the last downloader invocation finishes.
        if($request.maintenance -and $null -ne $request.downloaderReview){
            $path=if($profile.DownloaderPath){$profile.DownloaderPath}else{Local "$folder\hytale-downloader-windows-amd64.exe"}
            try{
                $reviewLease=[IO.File]::Open($path,'Open','Read','Read')
                if(!$reviewLease.Length -or $reviewLease.Length -gt 256MB){Refuse 'Check the installed Hytale downloader size before requesting approval.'}
                $sha=[Security.Cryptography.SHA256]::Create()
                try{$actual=[BitConverter]::ToString($sha.ComputeHash($reviewLease)).Replace('-','')}finally{$sha.Dispose()}
            }catch{Refuse 'Cannot verify the Hytale downloader. Check the file and request a fresh review.'}
            if($op -eq 'Files'){$result.downloaderHash=$actual}
            elseif($op -ne 'ServerUpdate' -or $request.downloaderReview -isnot [string] -or $request.downloaderReview -cne $actual){
                Refuse 'The Hytale downloader changed after approval. No update started. Request a new review.'
            }
        }
        if($op -eq 'SaveDownloader'){
            $guard=[IO.File]::Open((Local "$profiles\.ecc-create.lock"),'OpenOrCreate','ReadWrite','None')
            try{
                $saved=[Ecc.ConfigFiles]::Save($profiles,$stored.name,($profile|ConvertTo-Json -Depth 64),$stored.hash,65001,$true,$null)
                $result.profileRevision=$saved.Hash
            }finally{$guard.Dispose()}
            $response=@{Message='Downloader path saved.'}
        }elseif($op -eq 'Add'){
            $paths=@(foreach($source in $request.paths){
                $path=Local $source
                if(![IO.File]::Exists($path) -or $path -notmatch '\.jar$'){Refuse 'Select local JAR files.'}
                $path
            })
            if(!$paths.Count -or $paths.Count -gt 64){Refuse 'Select 1 to 64 local JAR files.'}
            $response=HAction Add @{Paths=$paths}
        }elseif($op -in 'Folder','ModFolder'){
            $target=if($op -eq 'Folder'){$folder}else{Local "$folder\mods"}
            if(![IO.Directory]::Exists($target)){Refuse 'Folder missing. Add a mod or check installation paths.'}
            Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('"'+$target+'"')
            $response=@{Message='Open requested.'}
        }elseif($op -eq 'Search'){
            if($request.query -isnot [string] -or !$request.query.Trim() -or $request.query.Length -gt 128 -or $request.query -match '[\x00-\x1f]'){Refuse 'Enter a search term of 1 to 128 characters.'}
            $response=HAction Search @{Query=$request.query.Trim()}
            $result.projects=@(foreach($project in ($response.Data.Results | Select-Object -First 15)){
                $id=0
                if(![int]::TryParse([string]$project.id,[ref]$id) -or $id -lt 1){continue}
                $title=[string]$project.name
                $summary=[string]$project.summary
                @{projectId=$id;name=$title.Substring(0,[Math]::Min(160,$title.Length));summary=$summary.Substring(0,[Math]::Min(512,$summary.Length))}
            })
        }elseif($op -eq 'CheckMods'){
            $response=HAction CheckMods
            $result.failedChecks=$response.Data.Failures.Count
            $eccFailed=$result.failedChecks -gt 0
        }elseif($op -eq 'MoreMods'){
            $result.openUrl='https://www.curseforge.com/hytale/server-mods'
            $response=@{Message='Open requested.'}
        }elseif($op -in 'Toggle','Notes','Delete','OpenSelected','Configs','Link','UpdateMod','ModPage'){
            $before=(HAction Refresh).Data.Snapshot
            $rows=$before.Rows
            $matchesFound=@(foreach($row in $rows){
                $entry=[IO.FileInfo]::new((Local $row.FilePath))
                if((FileId $entry) -ceq $request.fileId){$row}
            })
            if($matchesFound.Count -ne 1){Refuse 'This mod changed or moved. Refresh the list.'}
            $mod=$matchesFound[0]
            if($op -eq 'Notes' -and ($request.notes -isnot [string] -or $request.notes.Length -gt 4096)){Refuse 'Use up to 4096 characters for mod notes.'}
            if($op -eq 'ModPage'){
                $url=[string]$before.Metadata[$mod.FileName].WebsiteUrl
                if($url -cnotmatch '\Ahttps://www\.curseforge\.com/hytale/(server-mods|mods)/[a-zA-Z0-9_-]+/?\z'){Refuse 'Link or check this mod to obtain a valid CurseForge page.'}
                $result.openUrl=$url.TrimEnd('/')
                $response=@{Message='Open requested.'}
            }elseif($op -eq 'OpenSelected'){
                Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('/select,"'+(Local $mod.FilePath)+'"')
                $response=@{Message='Selected in Explorer.'}
            }else{
                $options=@{FileName=$mod.FileName;Status=$mod.Status;Text=$request.notes;DisplayName=$mod.DisplayName}
                if($op -eq 'Link'){
                    $id=0
                    if([string]$request.projectId -notmatch '\A[1-9][0-9]{0,9}\z' -or ![int]::TryParse([string]$request.projectId,[ref]$id)){Refuse 'Enter a positive CurseForge project ID.'}
                    $options.ProjectId=$id
                }
                if($op -eq 'UpdateMod'){
                    $linkedId=[string]$before.Metadata[$mod.FileName].ProjectId
                    if(!$linkedId){Refuse 'Link this mod to a CurseForge project first.'}
                    if($linkedId -cne [string]$request.projectId){Refuse 'Project link changed. Refresh and confirm this mod again.'}
                    $options.ConfirmedProject=[int]$linkedId
                    $options.ConfirmedWriteTime=[IO.File]::GetLastWriteTimeUtc($mod.FilePath).Ticks
                }
                if($op -eq 'Toggle' -and $request.reviewHash){
                    [void](Get-ReviewedModContent $mod.FilePath $request.reviewHash)
                }
                if($op -in 'Delete','UpdateMod'){
                    if($request.reviewHash -isnot [string] -or $request.reviewHash -cnotmatch '\A[A-F0-9]{64}\z' -or
                       (Get-ReviewedModContent $mod.FilePath) -cne $request.reviewHash){
                        Refuse 'This mod changed or moved. Refresh the list.'
                    }
                    $options.ConfirmedReviewHash=$request.reviewHash
                }
                $response=HAction $op $options
                if($op -eq 'Configs'){Start-Process -FilePath "$env:SystemRoot\explorer.exe" -ArgumentList ('"'+(Local $response.Data.Path)+'"')}
            }
        }elseif($op -eq 'DownloaderReauthorize'){
            $response=HAuthorize
        }else{
            if($op -eq 'ServerUpdate'){
                # A separate tool worker never shuts down or starts game processes.
                # Discover external servers, and fail closed before the install pass.
                $server=Import-Module (Join-Path $modules ServerManager.psm1) -PassThru -DisableNameChecking
                $state=@{Root=$Root;Profiles=@{$prefix=$profile};Settings=@{};LogQueue=[Collections.Concurrent.ConcurrentQueue[string]]::new()}
                Initialize-ServerManager $state
                & $hyModule {
                    function script:Get-ServerStatus([string]$Prefix){
                        $status=ServerManager\Get-ServerStatus -Prefix $Prefix
                        if(!$status -or $status.RunningKnown -eq $false -or $status.Running){throw [IO.InvalidDataException]::new('Stop Hytale and verify its status before installing files.')}
                        $status
                    }
                }
                if($request.stageRunning -ne $true){[void](& $hyModule {param($p) Get-ServerStatus $p} $prefix)}
            }
            if($op -eq 'ServerUpdate' -and $request.stageRunning -eq $true){
                if(!$jobState){Refuse 'An active update session is required.'}
                $ready=[Threading.EventWaitHandle]::OpenExisting('Local\ECC-Staged-'+[guid]::Parse($request.job).ToString())
                try{
                    $beforeApply={
                        $jobState.ThrowIfCancellationRequested()
                        [Console]::WriteLine('ECC-STAGE:Package staged. Waiting for managed shutdown')
                        $limit=[Diagnostics.Stopwatch]::StartNew()
                        while(!$ready.WaitOne(250)){
                            $jobState.ThrowIfCancellationRequested()
                            if($limit.Elapsed.TotalMinutes -gt 10){throw 'Timed out waiting for safe shutdown.'}
                        }
                    }.GetNewClosure()
                    $response=HAction $op @{DesktopBeforeApply=$beforeApply}
                }finally{$ready.Dispose()}
            }else{$response=HAction $op}
            if($op -eq 'ServerUpdate' -and $response.Success){
                if($request.maintenance){
                    Confirm-MaintenanceInstall $folder
                    $result.installVerified=$true
                }
                $result.serverUpdated=$true
            }
        }
    }
    try{
    $snapshot=$response.Data.Snapshot
    if(!$snapshot){$snapshot=(HAction Refresh).Data.Snapshot}
    $login=HAction DownloaderAuthStatus
    $flags=@{}
    foreach($item in $snapshot.FileStatus.Data.Items){$flags[$item.Name]=[bool]$item.Exists}
    $result.hytale=@{downloader=$flags.Downloader;server=$flags['HytaleServer.jar'];assets=$flags['Assets.zip'];login=[bool]$login.Success;loginState=$login.Data.DownloaderLogin.State;folder=$folder;path=$snapshot.FileStatus.Data.DownloaderPath;all=$snapshot.FileStatus.Data.AllPresent}
    $reviewIndex=0
    foreach($row in $snapshot.Rows){
        $entry=[IO.FileInfo]::new((Local $row.FilePath))
        $meta=$snapshot.Metadata[$row.FileName]
        $current=$row.CFStatus -eq 'Linked' -and $meta.FileId -and $meta.FileId -eq $meta.LatestKnownFileId
        $result.files.Add(@{kind='mod';fileId=(FileId $entry);name=$row.FileName;folder=$entry.DirectoryName;size=$entry.Length;notes=[string]$snapshot.Notes[$row.FileName];enabled=($row.Status -eq 'Enabled');version=$row.Version;link=$row.CFStatus;projectId=$meta.ProjectId;current=$current})
        if($op -eq 'Files' -and (($request.reviewPage -and [math]::Floor($reviewIndex/60)+1 -eq $request.reviewPage) -or
           $result.files[-1].fileId -ceq $request.reviewFileId -or
           ($request.reviewUpdates -eq $true -and $meta.ProjectId -and !$current -and $row.CFStatus -ne 'Check failed'))){
            $result.files[-1].reviewHash=Get-ReviewedModContent $entry.FullName
        }
        $reviewIndex++
    }
    $result.message=if(!$response){$snapshot.FileStatus.Message}
        elseif($op -in 'DownloaderVersion','DownloaderCheck'){
            $version=& $hyModule {param($text) _HVersion $text} $response.Message
            if($op -eq 'DownloaderCheck' -and $response.Message -match '(?i)up.to.date|no update|latest version already'){'Downloader is up to date.'}
            elseif($op -eq 'DownloaderCheck' -and $response.Message -match '(?i)update available|new version available'){'Downloader update available.'}
            elseif($version){"Downloader version $version. Update availability unknown."}else{'Downloader version or update status unavailable.'}
        }else{$response.Message}
    if($response.Data.RecoveryPath){$result.message+=" Recovery path: $($response.Data.RecoveryPath)"}
    if($result.serverUpdated){$result.message+=" Receipt: $folder\.ecc-hytale-installed.json"}
    }catch{
        if($response -and $op -in 'ServerUpdate','DownloaderUpdate','Add','Delete','Toggle','Notes','SaveDownloader','Link','UpdateMod','CheckMods'){
            Refuse 'Action returned but refresh failed. Inspect files before repeating any change.'
        }
        throw
    }
    }catch{$eccFailed=$_;throw}
    finally{
        if($reviewLease){$reviewLease.Dispose()}
        if($exeLease){$exeLease.Dispose()}
        if($jobState){$jobState.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Hytale' $eccSpan $eccFailed}
    }
}
try{
    $Root=Local $Root
    $profiles=Local "$Root\Profiles"
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    [void][Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$PSScriptRoot\Host\bin\Portable\Ecc.ProfileTypes.dll"))
    $manager=Import-Module "$modules\ProfileManager.psm1" -PassThru -DisableNameChecking
    $request=[Console]::In.ReadToEnd() | ConvertFrom-Json
    $script:reviewBytes=0L
    $prefix=([string]$request.prefix).ToUpperInvariant()
    $operation=[string]$request.operation
    if($prefix -notmatch '^[A-Z0-9_-]{1,32}$' -or $operation -notin 'Inspect','FikaPreference','Hytale','PzMod','SptMod','Mod'){Refuse 'Select a saved profile and game tool.'}
    $lock=$null
    try{
        if($operation -ne 'Inspect' -and !($operation -eq 'Mod' -and $request.op -eq 'Identify') -and !($operation -eq 'SptMod' -and $request.op -in 'Search','Versions','Website') -and !($operation -eq 'PzMod' -and $request.op -in 'Search','Metadata','Details','Workshop','PreviewImport')){
            $lock=[IO.File]::Open((Local "$profiles\.ecc-game-tool-$prefix.lock"),'OpenOrCreate','ReadWrite','None')
        }
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
        $stored=Lookup
        $profile=$stored.profile
        $folder=Local $profile.FolderPath
        if(![IO.Directory]::Exists($folder)){Refuse 'The server folder is missing.'}
        $game=& $manager {param($p) _GetKnownGameFromProfile $p} $profile
        if($operation -eq 'SptMod' -and ($game -ne 'SPT' -or $request.op -cnotin 'List','Website','Search','Versions','Download','PreviewInstall','Install','Enable','Disable')){Refuse 'Choose a saved SPT profile and a supported mod action.'}
        if($operation -eq 'PzMod' -and ($game -ne 'ProjectZomboid' -or $request.op -cnotin 'Enable','Disable','Uninstall','Workshop','Search','Metadata','Details','Add','PreviewImport','Import')){Refuse 'Choose a Project Zomboid mod action.'}
        if(($operation -eq 'FikaPreference' -and $game -ne 'SPT') -or ($operation -eq 'Hytale' -and $game -ne 'Hytale')){Refuse 'This tool does not match the selected game.'}
        # Check the saved launcher under the profile lock, before staging or changing files.
        $modWrite=($operation -eq 'Mod' -and $request.op -in 'Apply','Restore','Manage') -or
            ($operation -eq 'SptMod' -and $request.op -in 'Download','Install','Enable','Disable') -or
            ($operation -eq 'PzMod' -and $request.op -in 'Enable','Disable','Uninstall','Add','Import') -or
            ($operation -eq 'Hytale' -and $request.op -in 'Toggle','Notes','Add','Delete','Link','CheckMods','UpdateMod')
        if($modWrite -or $operation -eq 'FikaPreference'){
            Assert-EccDesktopServerFiles $folder $profile.Executable $game {param($path) Local $path}
        }
        $seen=@{}
        $result=@{game=$game;message='Read local game files.';files=[Collections.Generic.List[object]]::new();profileRevision=$stored.hash}
        if($operation -eq 'Mod' -or ($game -eq 'Minecraft' -and $operation -eq 'Inspect') -or ($operation -eq 'SptMod' -and $request.op -in 'PreviewInstall','Install','Enable','Disable','List')){
            . "$PSScriptRoot\LocalGuards.ps1"
            . "$PSScriptRoot\ModStaging.ps1"
            . "$PSScriptRoot\ModTransaction.ps1"
            if($game -eq 'SPT'){. "$PSScriptRoot\SptMods.ps1"}
            $policy=@{EccRoot=$Root;Prefix=$prefix;Revision=$stored.hash
                CanApply={ $lock -and $lock.CanWrite -and (Lookup).hash -ceq $stored.hash }}
        }
        if($operation -eq 'Mod'){
            if($game -notin 'Minecraft','Hytale','SPT' -or $request.op -cnotin 'History','Restore','Search','Versions','Plan','Apply','Manage','Identify' -or
               ($request.op -eq 'Manage' -and $game -ne 'Minecraft') -or
               ($game -eq 'SPT' -and $request.op -notin 'History','Restore')){Refuse 'Choose a supported mod action for this profile.'}
            . "$PSScriptRoot\ModProvider.ps1"
            $modCancel=$null
            try{
                if($request.op -in 'Plan','Apply' -and $request.job){
                    $modCancel=[Threading.EventWaitHandle]::OpenExisting('Local\ECC-Mod-'+[guid]::ParseExact($request.job,'D').ToString())
                    $policy.Cancelled={ $modCancel.WaitOne(0) }
                    $policy.Progress={param($label,$done,$total) [Console]::WriteLine("ECC-STAGE:$label $done/$total")}
                }
                $previewSearch=$request.op -eq 'Identify' -or ($request.op -eq 'Search' -and $request.automatic -is [bool] -and $request.automatic)
                if($request.op -notin 'History','Restore','Manage'){$policy.Api=CurseForgeOptions -Optional:$previewSearch}
                if($request.manual -is [bool] -and $request.manual -and $request.op -in 'Plan','Apply'){
                    $policy.ManualJar=Local $request.localJar
                }
                if($previewSearch -and !$policy.Api){
                    $result=@{items=@();needsKey=$true;more=$false}
                }else{
                    $result=Invoke-EccModProvider $request $policy $game $folder $profile
                }
            }catch [OperationCanceledException]{
                $result=@{cancelled=$true;message='Mod operation cancelled. Check Downloads for the final state.'}
            }finally{if($modCancel){$modCancel.Dispose()}}
        }else{switch($game){
            Minecraft {
                if($operation -ne 'Inspect'){Refuse 'Minecraft mod inventory is read-only.'}
                $inventoryClock=[Diagnostics.Stopwatch]::StartNew()
                $inventoryFailed=$true
                try{
                    $mods=Local "$folder\mods"
                    . "$PSScriptRoot\MinecraftInventory.ps1"
                    $result.minecraft=Get-MinecraftInventory $folder $policy
                    foreach($row in $result.minecraft.mods){$result.files.Add($row+@{kind='mod';folder=$mods})}
                    $inventoryFailed=$false
                }finally{
                    Complete-EccSpan 'MinecraftInventory' $inventoryClock $inventoryFailed
                }
            }
            SPT {
                if($operation -ne 'SptMod'){Fika;break}
                $cacheRoot=Local "$Root\Requirements\Downloads\SPT\$prefix"
                if($request.op -eq 'Website'){$result.message='Opening The Forge.';break}
                if($request.op -in 'Search','Versions','Download'){
                    . "$PSScriptRoot\SptForge.ps1"
                    if($request.op -ne 'Download'){
                        try{$result.forge=Invoke-SptForge $request}
                        catch{Refuse 'The Forge catalog could not be read. Check your connection and retry the search or release list.'}
                        break
                    }
                }
                if($request.op -in 'Download','PreviewInstall','Install'){
                    foreach($value in $request.modId,$request.versionId){if("$value" -notmatch '^[1-9]\d{0,12}\z'){Refuse 'Select a valid Forge release.'}}
                    $zip=Local "$cacheRoot\$($request.modId)-$($request.versionId).zip"
                    if($request.op -eq 'Download'){
                        [void][IO.Directory]::CreateDirectory($cacheRoot)
                        if([IO.File]::Exists($zip)){Refuse 'Already downloaded. Open Downloads to install.'}
                        $temp=Local "$cacheRoot\$([guid]::NewGuid().ToString('N')).zip"
                        try{
                            try{$metadata=Save-SptForgeArchive $request $temp}
                            catch{Refuse 'Download failed. Check the Forge release and connection. ECC accepts ZIP files up to 512 MiB from supported Forge and GitHub hosts. Use manual installation for 7z or RAR. No mod was installed.'}
                            if($metadata.hash -notmatch '^[A-Fa-f0-9]{64}$'){Refuse 'The downloaded file could not be verified.'}
                            $receipt=Local "$zip.json"
                            [IO.File]::WriteAllText($receipt,($metadata|ConvertTo-Json -Compress))
                            [IO.File]::Move($temp,$zip)
                        }finally{if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}}
                        $result.message='Downloaded to ECC. Review the release before installing.'
                    }else{
                        $receipt=Local "$zip.json"
                        if(![IO.File]::Exists($receipt)){Refuse 'Missing download receipt. Download this release again.'}
                        $meta=[IO.File]::ReadAllText($receipt)|ConvertFrom-Json
                        $policy.Digest=$meta.hash
                        $policy.SptConstraint=$meta.spt
                        $policy.Required=@($meta.required|Where-Object {$_})
                        $policy.Fika=$meta.fika
                        $policy.Name=$meta.name
                    }
                }
                if($request.op -ne 'Download'){
                    $modCancel=$null
                    try{
                        if($request.op -in 'PreviewInstall','Install' -and $request.job){
                            $modCancel=[Threading.EventWaitHandle]::OpenExisting('Local\ECC-Mod-'+[guid]::ParseExact($request.job,'D').ToString())
                            $policy.Cancelled={ $modCancel.WaitOne(0) }
                            $policy.Timer=[Diagnostics.Stopwatch]::StartNew()
                            $policy.Progress={
                                param($label,$done,$total)
                                if($done -eq 0 -or $done -eq $total -or $policy.Timer.ElapsedMilliseconds -ge 250){
                                    [Console]::WriteLine("ECC-STAGE:$label $done/$total")
                                    $policy.Timer.Restart()
                                }
                            }
                        }
                        $sptClock=[Diagnostics.Stopwatch]::StartNew()
                        $sptFailed=$true
                        try{
                            $result.inventory=Invoke-SptMods $request $profile $cacheRoot $policy
                            $sptFailed=$false
                        }finally{Complete-EccSpan 'Invoke-SptMods' $sptClock $sptFailed}
                        $result.message=$result.inventory.message
                    }catch [OperationCanceledException]{
                        $result.cancelled=$true
                        $result.message='SPT installation cancelled before publication. Installed mods are unchanged.'
                    }finally{if($modCancel){$modCancel.Dispose()}}
                }
                $result.downloads=@(if([IO.Directory]::Exists($cacheRoot)){
                    foreach($item in [IO.DirectoryInfo]::new($cacheRoot).EnumerateFiles('*.zip')){
                        if($item.Name -match '^([1-9]\d{0,12})-([1-9]\d{0,12})\.zip$' -and !($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){
                            $row=@{modId=$Matches[1];versionId=$Matches[2];bytes=$item.Length}
                            try{
                                $meta=[IO.File]::ReadAllText((Local ($item.FullName+'.json')))|ConvertFrom-Json
                                $row.name=$meta.name;$row.version=$meta.version;$row.spt=$meta.spt
                            }catch{$row.name='Missing download receipt'}
                            $row
                        }
                    }
                })
            }
            Hytale {Hytale}
            ProjectZomboid {
                if($operation -eq 'PzMod' -and $request.op -in 'Search','Metadata','Details','Add'){
                    . "$PSScriptRoot\PzMarket.ps1"
                    if($request.op -eq 'Metadata'){
                        $result.items=@(Get-PzMetadata -WorkshopIds $request.workshopIds)
                        $result.message='Read Workshop metadata.'
                        break
                    }
                    if($request.op -eq 'Search'){
                        $result.market=Search-PzMarket -Request $request
                        $result.message='Steam Workshop search complete.'
                        break
                    }
                    # The host pins the reviewed item so confirmation never silently
                    # swaps IDs or repeats the public Steam queries.
                    $item=if($request.op -eq 'Add' -and $request.reviewedItem){$request.reviewedItem}else{Get-PzMarketItem -WorkshopId $request.workshopId}
                    if($request.op -eq 'Details'){
                        $result.item=$item
                        $result.message='Read Steam Workshop item details.'
                        break
                    }
                }
                if($operation -eq 'PzMod' -and $request.op -eq 'Workshop'){
                    if([string]$request.workshopId -cnotmatch '\A[1-9][0-9]{0,19}\z'){Refuse 'Missing Steam Workshop ID.'}
                    $result.openUrl='https://steamcommunity.com/sharedfiles/filedetails/?id='+$request.workshopId
                    $result.message='Opened Steam Workshop.'
                    break
                }
                . "$PSScriptRoot\PzWorkshop.ps1"
                $inventory=Get-PzInventory -Profile $profile -Folder $folder
                if($modWrite -and $inventory.configPath){
                    $targets=@([IO.Path]::GetDirectoryName((Local $inventory.configPath)))
                    if($profile.LaunchArgs -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
                        $targets+=Local ([IO.Path]::Combine($folder,($Matches[1]+$Matches[2])))
                    }
                    if($targets -match '(?:^|[\\/])(?:backups?|archives?|archived|old|\.bak)(?:[ _.-][^\\/]*)?(?:[\\/]|$)'){
                        Refuse 'Select the active server INI and cache outside backup or archive folders.'
                    }
                }
                if($operation -eq 'PzMod'){
                    . "$PSScriptRoot\PzChanges.ps1"
                    $null=Lookup
                    if($request.op -in 'PreviewImport','Import'){
                        . "$PSScriptRoot\PzImport.ps1"
                        $change=Import-PzLocal -Profile $profile -Folder $folder -Inventory $inventory -Request $request
                        if($request.op -eq 'PreviewImport'){
                            $result.item=$change
                            $result.message='Review the selected local mod.'
                            break
                        }
                    }elseif($request.op -eq 'Add'){
                        if([string]$item.workshopId -cne [string]$request.workshopId){Refuse 'Steam Workshop returned a different item.'}
                        foreach($dependency in $item.dependencies){
                            if($dependency -notin @($inventory.mods|Where-Object subscribed|ForEach-Object workshopId)){Refuse "Add required Workshop item $dependency first."}
                        }
                        $change=Add-PzSelection -Inventory $inventory -Request $request -Rows $item.mods -WorkshopId $item.workshopId
                    }else{
                        $change=Set-PzMod -Inventory $inventory -Request $request
                    }
                    $result.message=$change.message
                    $result.backupName=$change.backupName
                    $inventory=Get-PzInventory -Profile $profile -Folder $folder
                }
                $result.pz=$inventory
                foreach($mod in $inventory.mods){
                    if($mod.installed){$result.files.Add(@{kind='mod';name=$mod.name;folder=$mod.folder})}
                }
            }
            Valheim {
                $base=$folder
                if($profile.LaunchArgs -match '(?i)(?:^|\s)-savedir\s+(?:"([^"]+)"|(\S+))'){
                    $base=Local ([IO.Path]::Combine($folder,($Matches[1]+$Matches[2])))
                }
                AddListing "$base\worlds_local" save '\.db$'
                AddListing "$base\worlds" save '\.db$'
            }
            Satisfactory {
                AddListing "$folder\FactoryGame\Saved\SaveGames" save '\.sav$' 2
            }
            default {Refuse 'Open this tool from its matching game profile.'}
        }}
        $result.elapsedMs=$clock.ElapsedMilliseconds
        $reply=@{ok=$true;result=$result}
    }finally{if($lock){$lock.Dispose()}}
}catch{
    $reason=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{"Game tool failed at line $($_.InvocationInfo.ScriptLineNumber). Check local files, permissions and game status before retrying."}
    $reply=@{ok=$false;error=$reason;toolReason=$script:toolReason;toolExit=$script:toolExit}
}
$reply.work=$script:eccWork
$reply.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$reply.setupMs=$eccSetupMs
[Console]::WriteLine((ConvertTo-Json -InputObject $reply -Depth 8 -Compress))
