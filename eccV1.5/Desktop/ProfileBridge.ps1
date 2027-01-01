[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('List','Refresh','Defaults','CheckLauncher','InspectSetup','Create','Update','Launcher','Credentials','Verify','Join','Remove','Rename','Recoveries','Restore')][string]$Action,
    [Parameter(Mandatory)][string]$Root
)
# One local request per process. Keep module output, console diagnostics and secret fields off the wire.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1" -PortableRoot $Root
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8
$games=[ordered]@{mc='Minecraft';pz='ProjectZomboid';vh='Valheim';hy='Hytale';pw='Palworld';sf='Satisfactory';dz='7DaysToDie';spt='SPT';terraria='Terraria';rust='Rust';ark='Ark';custom=''}
$limits=@{capacity=9999;port=65535;save=2147483647;restart=2147483647;warning=1440;poll=300;cpu=100;memory=100;retries=50;idleFirst=10080;idleEmpty=10080;restartDelay=300}
$policyFields=@{idleFirst='ShutdownIfNoPlayersAfterStartupMinutes';idleEmpty='ShutdownIfEmptyAfterLastPlayerLeavesMinutes';restartDelay='RestartDelaySeconds'}
$priorityNames=@{Default='Default';Idle='Idle';'Below normal'='BelowNormal';Normal='Normal';'Above normal'='AboveNormal';High='High';Realtime='RealTime'}
$flags='auto','boot','backup','drain','monitor','readback','waiting','useIntervals'
$extras=@('config','launch','protocol','address','remote','id')+$flags+@($limits.Keys)
$logAndStopText='RestProtocol','BackupDir','LogStrategy','ServerLogRoot','ServerLogSubDir','ServerLogFile','ServerLogPath','ServerLogNote','SaveMethod','StopMethod','StdinSaveCommand','StdinStopCommand','StdinWindowProcessName'
$logAndStopText+='DesktopJavaPath'
$logAndStopFlags='RestPollOnlyWhenRunning','CaptureOutput','DisableFileTail','StdinPreferWindow'
$structuredFields='Commands','ExtraCommands','Misc','Other'
$startupFields='BlockStartIfRamPercentUsed','BlockStartIfFreeRamBelowGB','StartupTimeoutSeconds'
$editableAdvanced=$startupFields+$logAndStopText+$logAndStopFlags+$structuredFields+'SaveWaitSeconds'+'GracefulStopSeconds'
$extensionKey='^(?:(?:Custom|X_)[a-z0-9_.-]{0,60}|Metadata|Extensions|Tags)\z'
function Fail([string]$message){throw [IO.InvalidDataException]::new($message)}
function LocalPath([string]$Path){
    if($Path -notmatch '^[A-Za-z]:[\\/]' -or $Path.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or [IO.DriveInfo]::new($Path.Substring(0,1)).DriveType -ne 'Fixed'){
        Fail 'Use an absolute local folder on a fixed drive, without wildcards.'
    }
    $full=[IO.Path]::GetFullPath($Path)
    $item=[IO.DirectoryInfo]::new($full)
    while($item){
        if(($item.Exists -or [IO.File]::Exists($item.FullName)) -and ([IO.File]::GetAttributes($item.FullName) -band [IO.FileAttributes]::ReparsePoint)){Fail 'Select a local path without links or junctions.'}
        $item=$item.Parent
    }
    return $full
}
function Test-PrivateArguments($p){
    # Legacy launchers can contain inline credentials. Keep the entire string
    # server-side so a redacted display value is never saved back into the BAT.
    $line=[string]$p.LaunchArgs
    if(!$line){return $false}
    if($line -match '(?i)(?:^|[\s?&/+."-])[\w.-]*(?:pass(?:word|wd)?|pwd|token|api[-_]?key|secret|authorization|bearer)\b|://[^\s/]*@'){return $true}
    foreach($field in 'RconPassword','TelnetPassword','RestPassword','SatisfactoryApiToken','AdminPassword','ServerPassword'){
        if($p[$field] -and $line.Contains([string]$p[$field])){return $true}
    }
    return $false
}
function Test-PrivateField($p,[string]$text){
    if(!$text){return $false}
    if($text -match '(?i)password|passwd|pwd\b|token|secret|api[-_]?key|credential|authorization|bearer|private[-_]?key|://[^\s/]*@'){return $true}
    foreach($key in $p.Keys){
        if($key -match 'password|passwd|pwd|token|secret|api[-_]?key' -and $p[$key] -is [string] -and $p[$key] -and $text.Contains($p[$key])){return $true}
    }
    return $false
}
function Add-AdvancedFields($p,$d){
    $hidden=[Collections.Generic.List[string]]::new()
    foreach($key in $logAndStopText){
        $text=[string]$p[$key]
        if(Test-PrivateField $p $text){$hidden.Add($key)}
        elseif($text){$d[$key]=$text}
    }
    foreach($key in $logAndStopFlags){if($p[$key] -is [bool]){$d[$key]=$p[$key]}}
    foreach($key in $startupFields){if($null -ne $p[$key]){$d[$key]=[double]$p[$key]}}
    if($null -eq $p.RestPollOnlyWhenRunning){$d.RestPollOnlyWhenRunning=$true}
    if($null -ne $p.SaveWaitSeconds){$d.SaveWaitSeconds=[int]$p.SaveWaitSeconds}
    $d.GracefulStopSeconds=if($null -ne $p.GracefulStopSeconds){[int]$p.GracefulStopSeconds}else{180}
    foreach($key in $structuredFields){
        if($key -eq 'Other'){
            # Do not project arbitrary imported top-level fields, including launch and credential state.
            $map=@{}
            foreach($k in $p.Keys){if($k -match $extensionKey){$map[$k]=$p[$k]}}
        }else{$map=$p[$key]}
        if($null -eq $map){continue}
        if($map -isnot [Collections.IDictionary]){$hidden.Add($key);continue}
        $text=ConvertTo-Json -InputObject $map -Depth 64 -Compress
        if($text.Length -gt 16384 -or (Test-PrivateField $p $text)){$hidden.Add($key)}
        else{$d[$key]=$text}
    }
    $d.protectedFields=$hidden.ToArray()
}
function Assert-StructuredDepth($value,$depth){
    if($value -is [Collections.IDictionary] -or $value -is [array]){
        if($depth -gt 9){Fail 'Structured profile data exceeds the saved profile nesting limit.'}
        if($value -is [array]){foreach($item in $value){Assert-StructuredDepth $item ($depth+1)}}
        else{foreach($item in $value.psbase.Values){Assert-StructuredDepth $item ($depth+1)}}
    }
}
function Set-AdvancedField($p,$row,$key,$value){
    if($key -in $row.protectedFields){Fail 'This field is protected. Use the original configuration source.'}
    if($p.KnownGame -eq 'Satisfactory' -and $key -eq 'SaveMethod' -and $value -ne 'none'){
        Fail 'Satisfactory manages its own autosaves. ECC does not create named saves during shutdown.'
    }
    if($p.KnownGame -eq 'Hytale' -and $key -in 'SaveMethod','StopMethod','StdinSaveCommand','StdinStopCommand'){
        Fail 'Hytale uses its native stop command. ECC does not request a separate backup.'
    }
    if($key -in 'StdinSaveCommand','StdinStopCommand' -and $value -match '^\s*/?backup(?:\s|$)'){
        Fail 'Use a native save or stop command. ECC does not request server backups.'
    }
    if($key -in $logAndStopFlags){
        if($value -isnot [bool]){Fail 'Expected a log or console switch.'}
    }elseif($key -in $startupFields){
        if(($value -isnot [decimal] -and $value -isnot [double] -and $value -isnot [int] -and $value -isnot [long]) -or !($value -ge 0 -and $value -le [int]::MaxValue)){Fail 'Expected a nonnegative startup setting.'}
        if($key -eq 'BlockStartIfRamPercentUsed' -and $value -gt 100){Fail 'RAM percentage must be 0 to 100.'}
        if($key -eq 'StartupTimeoutSeconds' -and ($value -lt 1 -or $value -ne [int]$value)){Fail 'Use positive whole startup seconds.'}
    }elseif($key -eq 'GracefulStopSeconds'){
        if(($value -isnot [int] -and $value -isnot [long]) -or $value -lt 10 -or $value -gt 480){Fail 'Graceful stop wait must be 10 to 480 seconds.'}
    }elseif($key -eq 'SaveWaitSeconds'){
        if(($value -isnot [int] -and $value -isnot [long]) -or $value -lt 0 -or $value -gt 600){Fail 'Save wait must be 0 to 600 seconds.'}
    }elseif($key -in $structuredFields){
        if($value -isnot [string] -or $value.Length -gt 16384 -or !$value.TrimStart().StartsWith('{')){Fail 'Use a JSON object up to 16384 characters.'}
        try{
            $map=ConvertTo-Hashtable -Object (ConvertFrom-Json -InputObject $value)
            $text=ConvertTo-Json -InputObject $map -Depth 64 -Compress
        }catch{Fail 'Check the structured profile JSON syntax.'}
        if($map -isnot [Collections.IDictionary] -or (Test-PrivateField $p $text)){Fail 'Expected an object without credentials.'}
        Assert-StructuredDepth $map 1
        if($key -eq 'Other'){
            foreach($k in $map.Keys){if($k -notmatch $extensionKey){Fail 'Other accepts Custom*, X_*, Metadata, Extensions or Tags fields only.'}}
            foreach($k in @($p.Keys)){if($k -match $extensionKey){$p.Remove($k)}}
            foreach($k in $map.Keys){$p[$k]=$map[$k]}
            return
        }
        if($key -in 'Commands','ExtraCommands'){
            try{
                & $manager {param($commands) _AssertProfileStructure @{Commands=$commands}} $map
                Test-ProfileSafety -Profile @{Commands=$map} | Out-Null
            }catch{Fail 'Invalid command definitions. Check command objects, forbidden words and player placeholders.'}
        }
        $p[$key]=$map
        return
    }else{
        if($value -isnot [string] -or $value.Length -gt 4096 -or $value -match '[\x00-\x1f]' -or (Test-PrivateField $p $value)){Fail 'Use a single line without credentials.'}
        switch($key){
            DesktopJavaPath {
                if($value){
                    $value=LocalPath $value
                    if([IO.Path]::GetFileName($value) -ine 'java.exe' -or ![IO.File]::Exists($value)){Fail 'Select an existing local java.exe on a fixed drive.'}
                }
            }
            RestProtocol {if($value -notin 'http','https'){Fail 'Select HTTP or HTTPS.'}}
            BackupDir {
                if($value){
                    if($value -match '(^|[\\/])\.\.([\\/]|$)'){Fail 'Use a local backup folder without parent traversal.'}
                    [void](LocalPath ([IO.Path]::Combine($p.FolderPath,$value)))
                }
            }
            LogStrategy {if($value -notin 'SingleFile','NewestFile','PZSessionFolder','SPTSessionFolder','ValheimUserFolder'){Fail 'Unsupported log strategy.'}}
            SaveMethod {if($value -notin 'none','rest','stdin'){Fail 'Unsupported save method.'}}
            StopMethod {if($value -notin 'stdin','processKill','processName','SatisfactoryApi' -and !($value -eq 'manual' -and $p.KnownGame -eq 'Ark')){Fail 'Unsupported stop method.'}}
            StdinWindowProcessName {if($value -match '[\\/:*?"<>|]'){Fail 'Use a process name without a path.'}}
            ServerLogFile {if($value -and $value -ne '$LOGFILE' -and ($value -match '[\\/:]' -or $value -notmatch '\.(log|txt)$')){Fail 'Choose a log or text file pattern without a path.'}}
            ServerLogSubDir {if([IO.Path]::IsPathRooted($value) -or $value -match '(^|[\\/])\.\.([\\/]|$)|[:*?"<>|]'){Fail 'Use a relative log subfolder.'}}
            {$_ -in 'ServerLogPath','ServerLogRoot'} {
                if($value){
                    $path=[IO.Path]::Combine($p.FolderPath,[Environment]::ExpandEnvironmentVariables($value))
                    if($key -eq 'ServerLogPath'){
                        if($path -notmatch '\.(txt|log)$'){Fail 'Choose a log or text file.'}
                        $path=[IO.Path]::GetDirectoryName($path)
                    }
                    [void](LocalPath $path)
                }
            }
        }
    }
    $p[$key]=$value
}
function Test-DormantPzHeap($p){
    # Legacy Classic settings can contain bounds while explicitly disabled.
    # A previously managed copy, however, used those fields unconditionally.
    if($p.EccDesktop.launch -eq 'Managed copy' -or $p.Executable -notmatch '\.bat\z'){return $false}
    $plan=Get-EccProfileMemoryPlan $p
    return $plan.Mode -eq 'PzBatch' -and !$plan.Enabled
}
function Set-DesktopHeap($p,$fields,[bool]$dormant=$false){
    $edit=$fields.ContainsKey('ram') -or $fields.ContainsKey('minRam')
    if(!$edit -and !$fields.ContainsKey('executable') -and !$fields.ContainsKey('args') -and
        !$fields.ContainsKey('launch') -and !$fields.ContainsKey('directory')){return}
    if($dormant){
        # A direct Java target would immediately consume the hidden BAT
        # values. Keep them only while the new target still ignores them.
        if(!$edit -and (Test-DormantPzHeap $p)){return}
        $p.MinRamGB=$null
        $p.MaxRamGB=$null
    }
    foreach($field in 'minRam','ram'){
        if(!$fields.ContainsKey($field)){continue}
        $v=$fields[$field]
        if($v -is [string] -and $v.Length -eq 0){$v=$null}
        elseif(($v -isnot [int] -and $v -isnot [long]) -or $v -lt 1 -or $v -gt 512){
            Fail 'Enter a whole number from 1 to 512 GiB for RAM or leave it blank.'
        }
        if($field -eq 'ram'){$p.MaxRamGB=$v}else{$p.MinRamGB=$v}
    }
    $hasBounds=[bool]($p.MaxRamGB -or $p.MinRamGB)
    $memory=Get-EccProfileMemoryPlan $p
    if($memory.Mode -eq 'PzBatch' -and $edit){
        $p.PzHeapOverrideEnabled=$hasBounds
        $memory=Get-EccProfileMemoryPlan $p
    }
    if(!$hasBounds){return}
    if($memory.Error){Fail $memory.Error}
    if($p.Executable -match '\.bat\z'){
        if($p.EccDesktop.launch -ne 'Managed copy' -and
            ($memory.Mode -ne 'PzBatch' -or $p.EccDesktop.launch -eq 'Manual')){
            Fail 'Choose a supported launcher before setting RAM, or clear both RAM fields.'
        }
        . "$PSScriptRoot\LocalGuards.ps1"
        . "$PSScriptRoot\ManagedLauncher.ps1"
        $inspection=Invoke-DesktopLauncher -Profile $p -Operation Inspect
        if(!$inspection.canApply){Fail 'Check the original BAT, inherited heap limits and conflicting Java options before saving RAM.'}
    }elseif(!$memory.Supported){
        Fail 'This launcher does not support Java heap settings. Clear both RAM fields before saving.'
    }
}
function Project($p,[switch]$Defaults){
    Initialize-EccDesktopShutdown -Profile $p
    $key=$p.KnownGame
    if(!$key){$key=& $manager {param($profile) _GetKnownGameFromProfile $profile} $p}
    $id='custom'
    foreach($k in $games.Keys){if($games[$k] -eq $key){$id=$k}}
    $d=@{id=$id;prefix=$p.Prefix;executable=[string]$p.Executable;priority=([string]$p.ProcessPriority -replace 'AboveNormal','Above normal' -replace 'BelowNormal','Below normal' -replace 'RealTime','Realtime')}
    if(!$d.priority){$d.priority='Default'}
    $d.prefix=([string]$d.prefix).ToUpperInvariant()
    if($null -ne $p.EnableAutoRestart){$d.auto=[bool]$p.EnableAutoRestart}
    if($null -ne $p.MaxRestartsPerHour){$d.retries=[int]$p.MaxRestartsPerHour}
    $d.ram=if($p.MaxRamGB){[int]$p.MaxRamGB}else{''}
    $d.minRam=if($p.MinRamGB){[int]$p.MinRamGB}else{''}
    $route=if($p.RestEnabled){'Rest'}elseif($p.SatisfactoryApiPort){'SatisfactoryApi'}elseif($p.TelnetPort){'Telnet'}elseif($p.RconPort){'Rcon'}
    if($route){
        $d.protocol=@{Rest='REST';SatisfactoryApi='HTTPS API';Telnet='Telnet';Rcon='RCON'}[$route]
        $d.remote=[int]$p[$route+'Port']
        if($p[$route+'Host']){$d.address=[string]$p[$route+'Host']}
    }
    if(!$Defaults){
        if($id -eq 'pz'){
            $d.launch='Original'
            if(Test-DormantPzHeap $p){$d.ram='';$d.minRam=''}
        }
        $d.profile=$p.GameName
        $d.directory=$p.FolderPath
        if($p.EditionId -is [string] -and $p.EditionId -cin 'bed','ase','asa','terraria','rust'){$d.editionId=$p.EditionId}
        # Read-only scheduling context for both editors. Keep it outside $extras
        # so a desktop edit cannot overwrite a legacy profile's own timers.
        $minutes=0
        if([int]::TryParse([string]$p.AutoSaveIntervalMinutes,[ref]$minutes) -and $minutes -gt 0){
            $d.profileSaveMinutes=$minutes
        }
        if($null -ne $p.AutoSaveEnabled -and $p.AutoSaveEnabled -ne $true){$d.profileSaveDisabled=$true}
        if($null -ne $p.ScheduledRestartEnabled -and $p.ScheduledRestartEnabled -ne $true){$d.profileRestartDisabled=$true}
        Add-AdvancedFields $p $d
        if($p.EccDesktop -is [Collections.IDictionary]){
            foreach($field in $extras){
                $value=$p.EccDesktop[$field]
                if($value -is [string] -or $value -is [int] -or $value -is [long] -or $value -is [bool]){$d[$field]=$value}
            }
        }
    }
    # Retired metadata may still be present in a legacy profile.
    $d.backup=$false
    # Don't expose arbitrary imported launcher text or credentials to the web preview.
    if(($Defaults -or ($p.EccDesktop -and $p.EccDesktop.argsVisible -eq $true)) -and !(Test-PrivateArguments $p)){$d.args=[string]$p.LaunchArgs}
    if($d.address -match '[@/?#\\]'){$d.address=''}
    foreach($field in $policyFields.Keys){
        $v=$p[$policyFields[$field]]
        if($null -ne $v){$d[$field]=[int]$v}
    }
    return $d
}
function Assert-CurrentProfileSource($record){
    # Public revisions stay content hashes. Also bind the current worker's
    # write to the exact path and file it opened under the profile lock.
    try{
        $path=[Ecc.ConfigFiles]::PathFor($dir,$record.Source)
        $actual=[Ecc.ConfigFiles]::ReadExistingConfig($path,$null)
        if($actual.Hash -ceq $record.storageRevision -and $actual.ContentHash -ceq $record.Row.revision){return}
    }catch{}
    Fail 'Profile changed or disappeared. Reload profiles before saving.'
}
function ReadProfiles {
    param($Target,$Issues,$Sources)
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $seen=@{}
    $pinSource=$Action -eq 'Restore' -or ($Target -and $Action -notin 'Join','Verify')
    $matchesTarget=0
    $rows=[ordered]@{}
    if(![IO.Directory]::Exists($dir)){return}
    foreach($file in [IO.DirectoryInfo]::new($dir).EnumerateFiles('*.json')){
        $label=$file.Name -replace '[^\p{L}\p{N} ._()-]','_'
        $reason='Cannot read profile. Check file access and JSON format.'
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){
                $reason='A profile is linked or exceeds the 1 MB limit.'
                Fail $reason
            }
            # Avoid startup Fika auto-probing server paths from existing profiles (possibly on shares).
            $read=if($pinSource){[Ecc.ConfigFiles]::ReadExistingConfig($file.FullName,$null)}
                else{[Ecc.ConfigFiles]::Read($file.FullName,$null)}
            if(!$read.Text.TrimStart().StartsWith('{')){Fail $reason}
            $p=ConvertTo-Hashtable -Object ($read.Text|ConvertFrom-Json)
            if($Target -and $p.Prefix -is [string] -and $p.Prefix -eq $Target.Prefix){$matchesTarget++}
            $reason='Invalid profile name, prefix or settings.'
            if($p.GameName -isnot [string] -or !$p.GameName.Trim() -or $p.Prefix -isnot [string] -or $p.Prefix -notmatch '^[a-z0-9_-]{1,32}\z'){Fail $reason}
            & $manager {param($profile) _AssertProfileStructure $profile; _NormalizeProfileSchema $profile} $p
            $reason='Command definitions failed the profile safety check.'
            Test-ProfileSafety -Profile $p | Out-Null
            $row=Project $p
            $row.revision=if($pinSource){$read.ContentHash}else{$read.Hash}
        }catch{
            # Creation requires a complete scan. Updates recheck target uniqueness below.
            if($null -eq $Issues){Fail $reason}
            $Issues.Add(@{file=$label;message=$reason})
            continue
        }
        if($seen.ContainsKey($row.prefix)){
            $reason='Duplicate profile prefix. Give each profile a unique prefix.'
            if($null -eq $Issues){Fail $reason}
            if($rows.Contains($row.prefix)){
                $Issues.Add(@{file=$seen[$row.prefix];message=$reason})
                $rows.Remove($row.prefix)
            }
            $Issues.Add(@{file=$label;message=$reason})
            continue
        }
        $seen[$row.prefix]=$label
        if($null -ne $Sources){$Sources[$row.prefix]=@{Source=$file.Name;storageRevision=$read.Hash;Row=$row}}
        if($Target -and $Target.Prefix -eq $row.prefix){
            $Target.Source=$file.Name
            $Target.storageRevision=$read.Hash
            $Target.Profile=$p
            $Target.Row=$row
        }
        $rows[$row.prefix]=$row
    }
    if($Target -and $matchesTarget -gt 1){Fail 'Duplicate profile prefix. Resolve the conflict before saving.'}
    $rows.psbase.Values

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'ReadProfiles' $eccSpan $eccFailed}
    }
}
function ReadDefaults {
    # Reuse the same discovery, catalog, normalization and launch model as Add Game, without user files.
    $empty=Join-Path $Root ('.ecc-defaults-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($empty)
    try{
        foreach($k in $games.Keys){
            $key=$games[$k]
            $preset=$templates[$k]
            $p=New-GameProfile -FolderPath $empty -KnownGame $key -GameName $(if($key){$preset.GameName}else{'Custom'}) -Executable $preset.Executable -ForceGeneric:(!$key)
            if($k -eq 'spt'){& $manager {param($p,$defaults) _ApplyDefaultProfileValues $p $defaults} $p $preset}
            $d=Project $p -Defaults
            if($key){
                $defs=@(Get-LaunchArgDefinitions -GameName $preset.GameName | Where-Object { $_.Key })
                if($defs.Count){$d.launchCatalog=$defs}
            }
            $d.profile=$p.GameName
            if($preset.Prefix){$d.prefix=$preset.Prefix}
            if($d.id -ne $k){Fail 'The shipped profile template could not be resolved.'}
            if(!$key){$d.executable=''}
            $d
        }
    }finally{[IO.Directory]::Delete($empty)}
}
function Read-RecoveryFiles([switch]$Reservation){
    if(![IO.Directory]::Exists($dir)){return}
    foreach($file in [IO.DirectoryInfo]::new($dir).EnumerateFiles('*.json.ecc-*')){
        if($file.Name -notmatch '^(.+\.json)\.ecc-[0-9a-f]{32}\.(bak|removed)\z'){continue}
        $name=$Matches[1]
        $kind=if($Matches[2] -eq 'bak'){'backup'}else{'removed'}
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){Fail 'Invalid copy.'}
            $read=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$read.Text.TrimStart().StartsWith('{')){Fail 'Invalid copy.'}
            $p=ConvertTo-Hashtable -Object ($read.Text|ConvertFrom-Json)
            if($p.Prefix -isnot [string] -or $p.Prefix -notmatch '^[a-z0-9_-]{1,32}\z'){Fail 'Invalid copy.'}
            if($Reservation){$p.Prefix;continue}
            if($p.GameName -isnot [string] -or !$p.GameName.Trim()){Fail 'Invalid copy.'}
            & $manager {param($profile) _AssertProfileStructure $profile; _NormalizeProfileSchema $profile} $p
            Test-ProfileSafety -Profile $p | Out-Null
            $row=Project $p
            # Bind the review to this exact file and version. Never accept a browser-supplied path.
            $token=[Ecc.ConfigFiles]::Hash($utf8.GetBytes($file.Name+'|'+$read.Hash))
            $info=@{prefix=$row.prefix;profile=$row.profile;id=$row.id;copy=$token;kind=$kind;saved=$file.LastWriteTimeUtc.ToString('o');revision='';blocked=''}
            @{Source=$name;Info=$info;File=$file.FullName;Hash=$read.Hash}
        }catch{
            if($Reservation){Fail 'A recovery file cannot be checked for reserved prefixes. Review the local recovery files.'}
            $inventory.skipped++
        }
    }
}
function Assert-FreePrefix($prefix){
    if(@(Read-RecoveryFiles -Reservation) -contains $prefix){Fail 'A previous profile reserves this prefix. Review recovery copies or choose a different prefix.'}
}
function Invoke-Recovery($request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if(![IO.Directory]::Exists($dir)){if($Action -eq 'Restore'){Fail 'Profile folder missing.'};return @{ok=$true;copies=@();skipped=0}}
    Assert-EccPortableStorage $Root
    $lock=[IO.File]::Open((LocalPath (Join-Path $dir '.ecc-create.lock')),'OpenOrCreate','ReadWrite','None')
    try{
        $inventory=@{skipped=0}
        $issues=[Collections.Generic.List[object]]::new()
        $sources=@{}
        $active=@{}
        foreach($row in ReadProfiles -Issues $issues -Sources $sources){$active[$row.prefix]=$row}
        $copies=@(Read-RecoveryFiles|Sort-Object {$_.Info.saved} -Descending)
        $removed=@{}
        foreach($entry in $copies){
            if($entry.Info.kind -eq 'removed' -and !$removed.ContainsKey($entry.Source)){$removed[$entry.Source]=$entry.Info.prefix}
        }
        foreach($entry in $copies){
            $info=$entry.Info
            $current=$active[$info.prefix]
            $path=Join-Path $dir $entry.Source
            if($issues.Count){$info.blocked='Resolve profile file issues before restoring.'}
            elseif($current){
                $info.revision=$current.revision
                if($current.id -cne $info.id -or ![string]::Equals($sources[$info.prefix].Source,$entry.Source,[StringComparison]::OrdinalIgnoreCase)){
                    $info.blocked='This prefix belongs to a different profile.'
                }elseif($current.revision -ceq $entry.Hash){$info.blocked='Already current.'}
            }elseif([IO.File]::Exists($path) -or ($removed.ContainsKey($entry.Source) -and $removed[$entry.Source] -ne $info.prefix)){
                $info.blocked='This profile has changed identity.'
            }
        }
        if($Action -eq 'Recoveries'){return @{ok=$true;copies=@($copies|ForEach-Object {$_.Info});skipped=$inventory.skipped}}
        $match=@($copies|Where-Object {$_.Info.copy -ceq $request.copy})
        if($match.Count -ne 1){Fail 'Recovery copy unavailable or changed. Refresh the list.'}
        $entry=$match[0]
        $info=$entry.Info
        foreach($key in 'id','prefix','revision','copy'){
            if($request[$key] -isnot [string] -or ![string]::Equals($info[$key],$request[$key],[StringComparison]::Ordinal)){Fail 'Profile changed. Refresh recovery copies before restoring.'}
        }
        if($info.blocked){Fail $info.blocked}
        $file=[IO.FileInfo]::new($entry.File)
        if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){Fail 'Invalid recovery copy.'}
        $read=[Ecc.ConfigFiles]::Read($entry.File,$null)
        if($read.Hash -cne $entry.Hash){Fail 'Recovery copy changed. Refresh and retry.'}
        $p=ConvertTo-Hashtable -Object ($read.Text|ConvertFrom-Json)
        & $manager {param($profile) _NormalizeProfileSchema $profile} $p
        Assert-EccGameSeparation $Root $p
        $row=Project $p
        # Keep unknown fields and private settings. A replacement creates a fresh verified backup.
        if($info.revision){
            Assert-CurrentProfileSource $sources[$info.prefix]
            $saved=[Ecc.ConfigFiles]::SaveOwned($dir,$entry.Source,$read.Text,$info.revision,$read.CodePage,$read.Bom,$null)
        }else{
            $saved=[Ecc.ConfigFiles]::RestoreRemoved($dir,$entry.Source,$file.Name,$entry.Hash,$null)
        }
        $row.revision=$saved.Hash
        return @{ok=$true;profile=$row}
    }finally{$lock.Dispose()}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-Recovery' $eccSpan $eccFailed}
    }
}
function Get-SetupLaunchers {
    [ordered]@{
        pw='PalServer.exe';vh='valheim_server.exe';mc='server.jar';bed='bedrock_server.exe';hy='Server\HytaleServer.jar','HytaleServer.jar'
        spt='SPT.Server.exe','SPT_Runtime\SPT.Server.exe';pz='StartServer64.bat','StartServer64_nosteam.bat','ProjectZomboidServer.bat';sf='FactoryServer.exe'
        dz='7DaysToDieServer.exe';terraria='TerrariaServer.exe';rust='RustDedicated.exe'
        ase='ShooterGame\Binaries\Win64\ShooterGameServer.exe';asa='ShooterGame\Binaries\Win64\ArkAscendedServer.exe'
    }
}
# Inspect only known relative package markers. Never load profile data, parse game
# settings, run the launcher or return names discovered from a directory listing.
function Inspect-Setup($d){
    $detail=@{status='blocked';freeBytes=$null;writable=$false;missing=@();found=@();launcher=$null;generated=$null
        edition=$null;prerequisite=$null;candidates=@()
        message='Choose an existing server folder on a local fixed drive without links, junctions or backup copies.'}
    $launchers=Get-SetupLaunchers
    if($d -isnot [pscustomobject] -or @($d.psobject.Properties).Count -ne 3 -or
        $d.id -isnot [string] -or $d.route -isnot [string] -or $d.directory -isnot [string] -or
        $d.route -cnotin 'install','connect' -or $d.id -cnotin (@($launchers.Keys)+'fika'+'head')){
        Fail 'Choose a supported game, setup route and server folder.'
    }
    $id=$d.id
    $base=if($id -in 'fika','head'){'spt'}else{$id}
    $path=$d.directory
    # Check each ancestor before resolving a deeper entry. A final file can also
    # be a link. Do not follow even an otherwise valid package marker through it.
    function Test-Marker([string]$relative,[switch]$Directory){
        $candidate=$folder
        $parts=$relative.Split('\')
        for($i=0;$i -lt $parts.Length;$i++){
            $candidate=[IO.Path]::Combine($candidate,$parts[$i])
            try{$attr=[IO.File]::GetAttributes($candidate)}
            catch [IO.FileNotFoundException]{return $false}
            catch [IO.DirectoryNotFoundException]{return $false}
            if($attr -band [IO.FileAttributes]::ReparsePoint){Fail 'Linked package entry.'}
            if($i -lt $parts.Length-1 -and !($attr -band [IO.FileAttributes]::Directory)){return $false}
        }
        if($Directory){return [bool]($attr -band [IO.FileAttributes]::Directory)}
        return !($attr -band [IO.FileAttributes]::Directory) -and [IO.FileInfo]::new($candidate).Length -gt 0
    }
    try{
        if($path.Length -gt 4096 -or $path -notmatch '^[a-zA-Z]:[\\/]' -or $path.Substring(2) -match '[:%*?"<>|\x00-\x1f]|[. ]([\\/]|$)' -or
            $path -match '(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)(?:[\\/]|$)'){return $detail}
        $drive=[IO.DriveInfo]::new($path.Substring(0,1))
        if($drive.DriveType -ne 'Fixed'){return $detail}
        $folder=[IO.Path]::GetFullPath($path).TrimEnd('\')
        if($folder.Length -le 3){return $detail}
        $ancestor=$drive.RootDirectory.FullName
        foreach($part in $folder.Substring(3).Split('\')){
            $ancestor=[IO.Path]::Combine($ancestor,$part)
            $attr=[IO.File]::GetAttributes($ancestor)
            if(($attr -band [IO.FileAttributes]::ReparsePoint) -or !($attr -band [IO.FileAttributes]::Directory)){return $detail}
        }
        $folder=LocalPath $folder
        $detail.freeBytes=$drive.AvailableFreeSpace
        $occupied=$false
        $javaPacks=0
        $bedrockPack=$false
        $count=0
        foreach($entry in [IO.DirectoryInfo]::new($folder).EnumerateFileSystemInfos()){
            $occupied=$true
            if(++$count -gt 10000){$detail.message='Choose a more specific server folder with fewer entries.';return $detail}
            if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){return $detail}
            if($entry -is [IO.FileInfo] -and $entry.Length -and
               $entry.Name -match '^(minecraft[_-]server|paper|spigot|purpur|fabric-server(?:-launch)?|(?:neo)?forge(?:-server)?)([._-][\w.+-]+)?\.jar$' -and
               $entry.Name -notmatch '(?:^|[._ -])(?:installer|sources?|javadoc)(?:[._ -].*)?\.jar$'){$javaPacks++}
            if($entry -is [IO.DirectoryInfo] -and $entry.Name -in 'behavior_packs','resource_packs'){$bedrockPack=$true}
        }
        $packages=@()
        $candidates=@()
        foreach($key in $launchers.Keys){
            foreach($file in $launchers[$key]){
                if(Test-Marker $file){
                    $packages+=$key
                    $candidates+=$file
                    if($key -eq $base -and !$detail.launcher){$detail.launcher=$file}
                }
            }
        }
        if($javaPacks){$packages+='mc';$candidates+='Minecraft Java server JAR'}
        if($bedrockPack -and $base -eq 'mc'){$packages+='bed';$candidates+='Bedrock pack folder'}
        if($base -eq 'mc' -and (Test-Marker 'Minecraft.Windows.exe')){$packages+='bed';$candidates+='Minecraft Bedrock player client'}
        if(Test-Marker 'ShooterGameServer.exe'){$packages+='ase';$candidates+='ShooterGameServer.exe'}
        if(Test-Marker 'ArkAscendedServer.exe'){$packages+='asa';$candidates+='ArkAscendedServer.exe'}
        if($candidates.Count -gt 1 -or !$detail.launcher){$detail.candidates=$candidates}
        # Match the browser detector without scanning the rest of the Steam
        # library. A manifest name can show a conflict, never prove a build.
        if($detail.launcher){
            $depots=[ordered]@{ase='376030';asa='2430930';rust='258550'}
            foreach($target in $depots.Keys){
                $acf="appmanifest_$($depots[$target]).acf"
                if((Test-Marker $acf) -or (Test-Marker "steamapps\$acf")){
                    if($target -ne $base){
                        $detail.candidates=$candidates+@($acf)
                        $detail.message='The Steam server package and launcher disagree. Choose a separate installation and verify the app ID.'
                        return $detail
                    }
                    $detail.found+=$acf
                }
            }
            if($base -in 'mc','hy','ase','asa' -and @($packages|Where-Object {$_ -eq $base}).Count -gt 1){
                $detail.message='Several server launchers found. Select one installation or use manual setup to choose the intended launcher.'
                return $detail
            }
        }
        if($base -in 'ase','asa'){
            $otherClients=if($base -eq 'asa'){'ShooterGame.exe','ShooterGame_BE.exe'}else{'ArkAscended.exe','ArkAscended_BE.exe'}
            foreach($client in $otherClients){
                if((Test-Marker $client) -or (Test-Marker "ShooterGame\Binaries\Win64\$client")){
                    $detail.message='The ARK client belongs to another edition. Choose a separate dedicated server folder.'
                    return $detail
                }
            }
        }
        $required=@($launchers[$base])
        if($base -eq 'pz'){
            $required=@($launchers.pz[0])
            if($detail.launcher){$required[0]=$detail.launcher}
        }
        if($base -eq 'spt'){
            if($detail.launcher -eq 'SPT.Server.exe' -and (Test-Marker 'SPT_Runtime\SPT.Server.exe')){
                $detail.message='Two SPT backends found. Confirm the active package and separate the installations first.'
                return $detail
            }
            $required=@('SPT.Server.exe')
            if($detail.launcher){$required=@($detail.launcher)}
        }
        $steps=@{
            pw='Preserve the active settings. Verify the game port and advertised port separately.'
            vh='Select the server EXE or a supported BAT. Confirm the name, world, password and ports before starting.'
            mc='Verify the matching Java runtime and server JAR. Review the EULA yourself before accepting it. Use the pack guide for custom loaders.'
            bed='Check the Windows Bedrock release and both UDP ports. Do not use Java launch arguments.'
            hy='Verify Java 25, memory and matching assets. Server authorization is separate from downloader sign-in.'
            spt='Verify the licensed base installation. Start the backend before the player launcher and keep solo access local.'
            fika='Match backend and plugin versions and verify the LAN address before changing the bind setting.'
            head='Verify the headless profile and wait for the backend before starting one manager on this PC.'
            pz='After first start and a clean stop, pair the server INI and SandboxVars files under the server account.'
            sf='Verify the bound ports, claim the running server in Server Manager and create or load a factory.'
            dz='Select the server EXE or a supported BAT. Check the active XML, map, save name and port before starting.'
            terraria='Choose or create a world. Save and exit before setting the world path in a managed config.'
            rust='Set a stable identity and separate game and query ports. Check the config under that identity.'
            ase='Verify the Evolved map and ports. Preserve saves and review both WindowsServer INIs after launch.'
            asa='Verify the Ascended map and ports. Preserve saves and review both WindowsServer INIs after launch.'
        }
        $message=$steps[$id]
        switch($base){
            pw {
                $active='Pal\Saved\Config\WindowsServer\PalWorldSettings.ini'
                $detail.generated=Test-Marker $active
                if($detail.generated){$required+=$active}
                else{
                    $required+='DefaultPalWorldSettings.ini'
                    $message='Initialize once and stop. Check the active PalWorldSettings.ini and seed from the default only if needed. Preserve existing values.'
                }
            }
            mc {$detail.generated=Test-Marker 'eula.txt'}
            bed {$required+='server.properties'}
            terraria {
                if(Test-Marker 'TerrariaServer.exe.config'){$required+='TerrariaServer.exe.config'}
                elseif(Test-Marker 'serverconfig.txt'){$required+='serverconfig.txt'}
                else{$detail.missing+='TerrariaServer.exe.config or serverconfig.txt'}
            }
            rust {
                if(Test-Marker 'RustDedicated_Data\boot.config'){$required+='RustDedicated_Data\boot.config'}
                elseif(Test-Marker 'RustDedicated_Data\globalgamemanagers'){$required+='RustDedicated_Data\globalgamemanagers'}
                else{$detail.missing+='RustDedicated_Data\boot.config or globalgamemanagers'}
            }
            {$_ -in 'ase','asa'} {
                $ini='ShooterGame\Saved\Config\WindowsServer\GameUserSettings.ini'
                $detail.generated=Test-Marker $ini
                if($detail.generated){$required+=$ini}
                elseif(Test-Marker 'ShooterGame\Content' -Directory){$detail.found+='ShooterGame\Content'}
                else{$detail.missing+='ShooterGame\Content or WindowsServer GameUserSettings.ini'}
            }
            hy {
                # A single JAR in either layout uses the assets at the package root.
                $required=@($launchers.hy[0],'Assets.zip')
                if($detail.launcher){$required[0]=$detail.launcher}
            }
            dz {
                $detail.generated=Test-Marker 'serverconfig.xml'
                $required+='serverconfig.xml'
            }
            spt {
                $required+='SPT.Launcher.exe'
                if($id -in 'fika','head'){
                    $mods=if($detail.launcher -like 'SPT_Runtime\*'){'SPT_Runtime\user\mods'}else{'user\mods'}
                    $required+="$mods\fika-server\Fika.Server.dll",'BepInEx\plugins\Fika\Fika.Core.dll'
                    if($id -eq 'head'){$required+='FikaHeadlessManager.exe'}
                }
            }
        }
        foreach($marker in $required){
            if(Test-Marker $marker){$detail.found+=$marker}else{$detail.missing+=$marker}
        }
        if($id -eq 'head' -and $detail.found -contains 'FikaHeadlessManager.exe'){
            $headless=Get-EccFikaInstallation @{KnownGame='SPT';FolderPath=$folder}
            if($headless.Status -ne 'Detected'){
                $detail.message='Check FikaHeadlessManager.exe in the SPT root. Select the complete Windows headless installation.'
                return $detail
            }
        }
        if(@($packages|Where-Object {$_ -ne $base}).Count){
            $detail.message='Different or mixed server packages detected. Select the separate folder for this game and edition.'
            return $detail
        }
        # Evidence is restricted to nonempty known files in this folder. Do
        # not search PATH, run Java, open configs or infer provider versions.
        if($detail.launcher){
            $detail.edition=@{mc='Minecraft Java';bed='Minecraft Bedrock';ase='ARK Survival Evolved';asa='ARK Survival Ascended'
                pw='Palworld Dedicated Server';vh='Valheim Dedicated Server';hy='Hytale Server';spt='SPT backend'
                dz='7 Days to Die Dedicated Server';sf='Satisfactory Dedicated Server';pz='Project Zomboid server'
                terraria='Terraria Server';rust='Rust Dedicated Server'}[$base]
            if($base -in 'mc','hy'){
                $detail.prerequisite='Java unverified. Check the configured runtime.'
                foreach($candidate in 'jre\bin\java.exe','jdk\bin\java.exe','runtime\bin\java.exe','java\bin\java.exe'){
                    if(Test-Marker $candidate){
                        $detail.found+=$candidate
                        $detail.prerequisite='Local Java file found. Version and selected runtime unverified.'
                        break
                    }
                }
                if($base -eq 'hy'){$detail.prerequisite+=' Check Java 25 and at least 4 GB of system memory.'}
            }elseif($base -eq 'pz'){
                $detail.prerequisite='Verify the selected server BAT, its bundled Java runtime, classpath and heap for this branch before launch.'
            }elseif($base -eq 'spt'){
                $detail.prerequisite='Verify the licensed base game and matching component versions separately.'
            }
        }
        if($occupied){
            # Reuse client-only detection and bounded literal BAT checks. No
            # launcher text or worker exception is sent back to the UI.
            try{
                $known=if($base -eq 'spt'){'SPT'}elseif($base -eq 'pz'){'ProjectZomboid'}else{''}
                foreach($target in @($required[0])+@($detail.found|Where-Object {$_ -like '*.bat' -and $_ -ne $required[0]})){
                    Assert-EccDesktopServerFiles $folder $target $known {param($p) LocalPath $p}
                }
                if(!$detail.missing.Count -and $base -in 'bed','terraria','rust','ase','asa'){
                    $family=@{bed='Minecraft';terraria='Terraria';rust='Rust';ase='Ark';asa='Ark'}[$base]
                    Assert-EccEditionIdentity -Profile @{KnownGame=$family;EditionId=$base;FolderPath=$folder;Executable=$detail.launcher}
                }
            }catch{
                $detail.message='Check for a player client or an unsafe launcher. Select the active dedicated server package and its original launcher.'
                return $detail
            }
        }
        if($detail.freeBytes -le 0){$detail.message='Free space on this drive before continuing.';return $detail}
        $detail.message='ECC could not verify permission to add files. Check the folder permissions.'
        if(![Ecc.ConfigFiles]::CanAddGameFile($folder)){return $detail}
        $detail.writable=$true
        if(!$occupied){
            $detail.status='empty'
            $detail.message=if($d.route -eq 'install'){'Empty writable folder. Check package size and prerequisites with the provider before installing.'}else{'This folder is empty. Select the existing server folder or install first.'}
        }elseif($detail.missing.Count){
            $detail.status='incomplete'
            $detail.message='Required files are missing or empty. Check the package root and verify the selected build before continuing.'
            if($base -eq 'dz' -and !$detail.generated){
                $detail.message='Choose the server folder containing serverconfig.xml. For a differently named existing XML, use Manual setup.'
            }
            if($d.route -eq 'install' -and !$detail.launcher){
                $detail.status='blocked'
                $detail.message='Choose an empty installation folder. Keep existing files separate or connect to the existing server.'
            }elseif($id -eq 'mc'){$detail.message='Check the actual server JAR. For custom names, loaders or packs, review the matching launcher manually.'}
        }else{
            $detail.status='ready'
            $detail.message='Expected files present. '+$message
        }
    }catch{return $detail}
    return $detail
}
function CreateProfile($d){
    foreach($field in $policyFields.Keys){
        if(!$d.ContainsKey($field)){$d[$field]=if($field -eq 'restartDelay'){10}else{0}}
    }
    if(!$d.ContainsKey('useIntervals')){$d.useIntervals=$false}
    if(!$d.ContainsKey('backup')){$d.backup=$false}
    $limits=$limits.Clone()
    if($d.id -eq 'vh'){$limits.port=65534} # Valheim also binds the following port.
    foreach($field in 'id','profile','prefix','directory','config','executable','args','launch','priority','protocol','address'){
        if($d[$field] -isnot [string] -or $d[$field].Length -gt 4096 -or $d[$field] -match '[\x00-\x1f]'){Fail "Invalid profile field: $field."}
    }
    if(!$games.Contains($d.id) -or $d.prefix -cnotmatch '^[A-Z0-9]{1,12}$'){Fail 'Select a valid game and uppercase alphanumeric prefix.'}
    $d.profile=$d.profile.Trim()
    if(!$d.profile -or $d.profile.Length -gt 28 -or $d.profile -match '[\[\]]|^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)'){Fail 'Choose another profile name.'}
    if(!$d.executable.Trim() -or !$priorityNames.ContainsKey($d.priority) -or $d.launch -notin 'Managed copy','Original','Manual'){Fail 'Check launcher settings.'}
    foreach($field in $flags){if($d[$field] -isnot [bool]){Fail "Invalid switch: $field."}}
    # Older clients still submit this retired preference.
    $d.backup=$false
    foreach($field in 'ram','minRam'){if(!$d.ContainsKey($field)){$d[$field]=''}}
    $protocol=@{'RCON'='Rcon';'Telnet'='Telnet';'HTTPS API'='SatisfactoryApi';'REST'='Rest'}[$d.protocol]
    if($protocol){
        if(!$d.address.Trim() -or $d.address -match '[@/?#\\]'){Fail 'Enter a host or IP address without a URL or credentials.'}
        $limits.remote=65535
    }elseif($d.protocol -notin 'Console','Disabled'){Fail 'Unknown protocol.'}
    else{$d.remote=''}
    foreach($field in $limits.Keys){
        $min=if($field -in 'warning','retries','idleFirst','idleEmpty','restartDelay'){0}else{1}
        if([string]$d[$field] -notmatch '^[0-9]{1,10}$' -or [long]$d[$field] -lt $min -or [long]$d[$field] -gt $limits[$field]){Fail "Enter a whole number from $min to $($limits[$field]) for $field."}
        $d[$field]=[int]$d[$field]
    }
    if($d.auto -and $d.warning -ge $d.restart){Fail 'Warning must be shorter than the restart interval.'}
    $folder=LocalPath $d.directory
    if(![IO.Directory]::Exists($folder) -or $folder -match '%|^[A-Z]:\\$'){Fail 'Choose a specific existing local server folder.'}
    Assert-EccDesktopServerFiles $folder $d.executable $games[$d.id] {param($path) LocalPath $path}
    $configRoot=$null
    if($d.config){
        $config=LocalPath ([IO.Path]::Combine($folder,$d.config))
        $configRoot=[IO.Path]::GetDirectoryName($config)
    }
    Assert-EccGameSeparation $Root @{FolderPath=$folder;Executable=$d.executable;ConfigRoot=$configRoot}
    Assert-EccPortableStorage $Root
    [void][IO.Directory]::CreateDirectory($dir)
    $lock=[IO.File]::Open((LocalPath (Join-Path $dir '.ecc-create.lock')),'OpenOrCreate','ReadWrite','None')
    try{
        $rows=@(ReadProfiles)
        if($rows.prefix -contains $d.prefix){Fail 'Another profile uses this prefix.'}
        # Recheck guided ownership under the same lock as creation. Manual
        # setup still permits deliberate reuse of an installation.
        if($d.ContainsKey('guideId')){
            $guide=$d.guideId
            $family=@{bed='mc';ase='ark';asa='ark';fika='spt'}
            if($guide -isnot [string] -or $guide -cnotin 'pw','vh','mc','bed','hy','spt','fika','pz','sf','dz','terraria','rust','ase','asa'){
                Fail 'Choose an available setup guide.'
            }
            $expected=if($family.ContainsKey($guide)){$family[$guide]}else{$guide}
            if($d.id -cne $expected){Fail 'The selected profile does not match the setup guide.'}
            foreach($existing in $rows){
                if($existing.directory -and ([string]$existing.directory).Replace('/','\').TrimEnd('\') -eq $folder.TrimEnd('\')){
                    Fail 'This installation already has a profile. Open Profiles to review it.'
                }
            }
            $inspection=Inspect-Setup ([pscustomobject]@{id=$guide;directory=$folder;route='connect'})
            if($guide -in 'spt','fika' -and $inspection.launcher -and $d.executable.Replace('/','\') -ne $inspection.launcher){
                Fail 'Choose the inspected SPT.Server.exe backend. The player launcher and headless manager run separately.'
            }
            if($inspection.status -ne 'ready' -or ($guide -in 'pw','mc' -and !$inspection.generated)){
                Fail 'The installation changed. Recheck the package and generated files in the guide.'
            }
            if($d.ContainsKey('guideSpaceBytes')){
                $minimum=$d.guideSpaceBytes
                if(($minimum -isnot [int] -and $minimum -isnot [long]) -or $minimum -lt 1 -or $minimum -gt 9007199254740991){
                    Fail 'Check the free-space target in the installation guide.'
                }
                if($inspection.freeBytes -lt $minimum){Fail 'The selected drive no longer meets the free-space target. Free space or choose another server folder.'}
            }
            if($guide -in 'bed','ase','asa','terraria','rust'){
                if($d.editionId -cne $guide -or $d.overrideExecutable -ne $true -or $d.overrideArgs -ne $true -or
                    $d.executable.Replace('/','\') -ne $inspection.launcher -or $d.boot -or $d.auto -or $protocol){
                    Fail 'Keep the checked edition and launcher. Leave automatic startup, restart and remote commands off for testing.'
                }
            }
        }
        # A rename preserves the original filename, so filename checks alone miss collisions.
        if($rows.profile -contains $d.profile){Fail 'Another profile uses that name.'}
        Assert-FreePrefix $d.prefix
        # Existing discovery can read scripts and descend into subdirectories. Exclude links.
        $pending=[Collections.Generic.Queue[string]]::new()
        $pending.Enqueue($folder)
        $visited=0
        while($pending.Count){
            if(++$visited -gt 10000){Fail 'Choose a more specific server folder.'}
            foreach($entry in [IO.DirectoryInfo]::new($pending.Dequeue()).EnumerateFileSystemInfos()){
                if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){Fail 'Server folder contains links or junctions.'}
                if($entry -is [IO.DirectoryInfo]){$pending.Enqueue($entry.FullName)}
            }
        }
        $key=$games[$d.id]
        if($key -eq 'Valheim' -and $d.ContainsKey('overrideArgs') -and $d.overrideArgs -isnot [bool]){
            Fail 'Check the launch argument preference.'
        }
        $explicitExe=(!$key -or $d.overrideExecutable -ne $false)
        $explicitArgs=(!$key -or $d.overrideArgs -ne $false)
        $options=@{}
        if($explicitExe){$options.Executable=$d.executable}
        if($explicitArgs){$options.LaunchArgs=$d.args}
        # ProfileManager may write host-only discovery warnings. Keep stdout JSON-only.
        $p=New-GameProfile -FolderPath $folder -GameName $d.profile -KnownGame $key -Prefix $d.prefix -ForceGeneric:(!$key) @options 6>$null
        if($p.KnownGame -ne $key){Fail 'Detected game differs from your selection. Check the game or use Custom.'}
        $detected=$p.Executable
        # The shipped SPT template uses the display name "Single Player Tarkov", not its lookup key.
        if($d.id -eq 'spt'){& $manager {param($p,$defaults) _ApplyDefaultProfileValues $p $defaults} $p $templates.spt}
        $p.Executable=if($explicitExe -or $detected -eq 'server.exe'){$d.executable}else{$detected}
        if($d.id -eq 'spt' -and $p.Executable -eq 'SPT.Server.exe'){
            # The shipped defaults describe the nested package. A flat
            # installation may still have an unused SPT_Runtime directory.
            $p.WorkingDirectory='.'
            $p.ServerLogSubDir='user\logs\spt'
            $p.ServerLogNote='SPT.Server logs are read from user\logs\spt.'
        }
        if($p.Executable -ne $d.executable){Assert-EccDesktopServerFiles $folder $p.Executable $key {param($path) LocalPath $path}}
        if($d.ContainsKey('guideId')){
            # The operator may choose a different working copy in the wizard.
            # Recheck the actual saved selection as well as the package markers.
            $selected=LocalPath ([IO.Path]::Combine($folder,$p.Executable))
            if($guide -in 'spt','fika'){
                if($selected -ne (LocalPath ([IO.Path]::Combine($folder,$inspection.launcher)))){
                    Fail 'The selected SPT backend changed. Check the installation again.'
                }
                # A backend profile does not authorize starting a separate headless client.
                Set-EccFikaManualChoice $p $false
            }
            if(!$selected.StartsWith($folder.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase) -or
                ![IO.File]::Exists($selected) -or [IO.FileInfo]::new($selected).Length -eq 0){
                Fail 'Select an existing nonempty launcher inside this server installation. Recheck the selected copy before saving.'
            }
            $leaf=[IO.Path]::GetFileName($selected)
            $base=if($guide -eq 'fika'){'spt'}else{$guide}
            $known=Get-SetupLaunchers
            $known.vh=@($known.vh,'start_headless_server.bat')
            $known.dz=@($known.dz,'startdedicated.bat')
            $known.pw=@($known.pw,'PalServer-Win64-Shipping.exe')
            $known.sf=@($known.sf,'FactoryServer-Win64-Shipping.exe')
            foreach($package in $known.Keys){
                if($package -eq $base){continue}
                foreach($candidate in $known[$package]){
                    if($leaf -eq [IO.Path]::GetFileName($candidate)){Fail 'The launcher belongs to another game or edition. Choose the working copy for this installation.'}
                }
            }
            if($guide -in 'vh','dz'){
                $direct=$leaf -eq $inspection.launcher -and $d.launch -eq 'Original'
                $batch=$leaf -match '\.bat\z' -and $leaf -notmatch '^\.ecc-' -and $d.launch -in 'Original','Managed copy'
                if($p.Executable -ne $leaf -or !($direct -or $batch)){
                    Fail 'Select the dedicated server EXE with Original or a supported BAT in the server folder with Original or Managed copy.'
                }
            }
        }
        if($explicitArgs -and $p.LaunchArgs -cne $d.args){
            $p.LaunchArgs=$d.args
            $p.LaunchArgState=Build-LaunchArgState -GameName $key -LaunchArgs $d.args
        }
        $p.ProcessPriority=$priorityNames[$d.priority]
        foreach($field in $policyFields.Keys){$p[$policyFields[$field]]=[int]$d[$field]}
        $p.EnableAutoRestart=$d.auto
        $p.MaxRestartsPerHour=$d.retries
        if($configRoot){
            $p.ConfigRoot=$configRoot
            $p.ConfigRoots=[string[]]@($configRoot; $p.ConfigRoots | Where-Object {$_ -ne $configRoot})
        }
        if($protocol){$p[$protocol+'Host']=$d.address;$p[$protocol+'Port']=$d.remote}
        $p.EccDesktop=@{argsVisible=($explicitArgs -or $p.LaunchArgs -ceq $d.args)}
        # Showing detected arguments does not authorize replacing vendor settings.
        if($key -eq 'Valheim'){$p.EccDesktop.overrideArgs=$d.overrideArgs -eq $true}
        foreach($field in $extras){$p.EccDesktop[$field]=$d[$field]}
        Set-DesktopHeap $p $d
        if($key -eq 'Palworld' -and !$explicitArgs){
            Sync-PalworldArguments $p
        }
        Assert-EccEditionIdentity -Profile $p -Bind
        if($d.ContainsKey('editionId') -and ($d.editionId -isnot [string] -or $d.editionId -cne $p.EditionId)){
            Fail 'The saved launcher must match the selected edition.'
        }
        if($p.EditionId -eq 'bed' -and $protocol -eq 'Rcon'){Fail 'Bedrock does not use Java RCON settings. Choose Console or Disabled.'}
        if($p.EditionId -in 'bed','terraria','rust','ase','asa' -and ($d.boot -or $d.auto -or $protocol)){
            Fail 'For a provisional profile, leave automatic startup, restart and remote commands off during setup.'
        }
        if($p.StopMethod -eq 'manual'){$p.EnableAutoRestart=$false}
        CommitProfile $p
    }finally{$lock.Dispose()}
}
function Get-PalArgumentHash([string]$line){
    $sha=[Security.Cryptography.SHA256]::Create()
    try{return [Convert]::ToBase64String($sha.ComputeHash($utf8.GetBytes($line)))}
    finally{$sha.Dispose()}
}
function Sync-PalworldArguments($p){
    # Only follow the shipped switches while ECC still owns this argument line.
    $state=$p.EccDesktop
    $line=[string]$p.LaunchArgs
    $line=$line -replace '(?<!\S)-port=\d+(?=\s|$)',("-port="+$state.port)
    $line=$line -replace '(?<!\S)-publicport=\d+(?=\s|$)',("-publicport="+$state.port)
    $line=$line -replace '(?<!\S)-players=\d+(?=\s|$)',("-players="+$state.capacity)
    if($p.RestPort){$line=$line -replace '(?<!\S)-restapiport=\d+(?=\s|$)',("-restapiport="+$p.RestPort)}
    $p.LaunchArgs=$line
    $p.LaunchArgState=Build-LaunchArgState -GameName Palworld -LaunchArgs $line
    $state.argsVisible=$true
    $state.autoPalArgs=Get-PalArgumentHash $line
}
function Assert-DesktopRestPolicy($p){
    if($p.RestPollOnlyWhenRunning -ne $false -and (!$p.RestProtocol -or $p.RestProtocol -in 'http','https')){return}
    $game=$p.KnownGame
    if(!$game){$game=& $manager {param($profile) _GetKnownGameFromProfile $profile} $p}
    if($game -ne 'Palworld'){return}
    if($p.RestProtocol -and $p.RestProtocol -notin 'http','https'){Fail 'Select HTTP or HTTPS before saving Palworld credentials.'}
    Fail 'Enable Poll REST only while running. Offline listeners cannot be verified as owned by ECC, so no credentials or commands can be sent.'
}
function CommitProfile($p,$Source){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    Assert-DesktopRestPolicy $p
    Assert-EccPortableStorage $Root
    Assert-EccGameSeparation $Root $p
    # The same serializer, validation, source filename and compare-before-replace
    # contract as ProfileStore, without its server-side Fika discovery.
    $stage=Join-Path $dir ('.ecc-profile-stage-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($stage)
    $file=$null
    try{
        Initialize-EccDesktopShutdown -Profile $p
        $file=Save-GameProfile -Profile $p -ProfilesDir $stage
        $text=[IO.File]::ReadAllText($file)
        $result=Project $p
        if($Source){
            Assert-CurrentProfileSource $Source
            try{$saved=[Ecc.ConfigFiles]::SaveOwned($dir,$Source.Source,$text,$Source.Row.revision,65001,$true,$null)}
            catch{Fail 'Could not verify profile save. Check folder access and reload profiles before retrying.'}
        }else{
            $name=[IO.Path]::GetFileName($file)
            foreach($prior in [IO.DirectoryInfo]::new($dir).EnumerateFiles('*.json.ecc-*')){
                if($prior.Name.StartsWith($name+'.ecc-',[StringComparison]::OrdinalIgnoreCase)){Fail 'A recovery copy reserves this filename. Choose another name.'}
            }
            if([IO.File]::Exists((Join-Path $dir $name))){Fail 'A profile with that filename already exists.'}
            $saved=[Ecc.ConfigFiles]::Create($dir,$name,$text,$null)
        }
        $result.revision=$saved.Hash
        return $result
    }finally{
        if($file -and [IO.Path]::GetDirectoryName($file) -eq $stage){[IO.File]::Delete($file)}
        [IO.Directory]::Delete($stage)
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'CommitProfile' $eccSpan $eccFailed}
    }
}
# Verify and Join share the profile revision lock, but neither should return a
# stack trace, a filename from an exception or a parser excerpt. Carry the
# worker's own code through the existing exception boundary instead of guessing
# the cause later from translated text. One process handles one request.
function Stop-ProfileRead([string]$code,[string]$message){
    $failure=[IO.InvalidDataException]::new($message)
    $failure.Data['profileReason']=$code
    throw $failure
}
function Read-SptJoinConfig($p){
    $stage='folder'
    try{
        $root=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$p.FolderPath))
        if(!(Test-EccLocalEntry $root -Directory)){
            Stop-ProfileRead profile_folder_missing 'Join lookup failed. The SPT server folder is missing. Check the installation in Profiles.'
        }
        $stage='join_config'
        # A selected http.json is authoritative. A ConfigRoot directory may
        # instead contain only mod settings, so keep discovery for that case.
        $selected=[string]$p.EccDesktop.config
        $launcher=if($p.Executable){[string]$p.Executable}else{[string]$p.ExePath}
        $nested=$launcher -match '(^|[\\/])SPT_Runtime[\\/]'
        $files=if($selected -match '(^|[\\/])http\.json\z'){
            [IO.Path]::Combine($root,$selected)
        }else{
            if($p.ConfigRoot){
                [IO.Path]::Combine($root,[Environment]::ExpandEnvironmentVariables([string]$p.ConfigRoot),'http.json')
            }
            $layouts=if($nested){"$root\SPT_Runtime";$root}else{$root;"$root\SPT_Runtime"}
            foreach($base in $layouts){
                "$base\SPT_Data\configs\http.json"
                "$base\http.json"
                "$base\Aki_Data\configs\http.json"
            }
        }
        foreach($candidate in $files){
            $file=LocalPath $candidate
            # Only a missing candidate allows trying another layout. Never
            # silently replace a locked or denied active config with a stale copy.
            if(!(Test-EccLocalEntry $file)){continue}
            $raw=[Ecc.ConfigFiles]::Read($file,$null).Text
            $stage='parse'
            $cfg=ConvertFrom-Json -InputObject $raw -ErrorAction Stop
            if(!$raw.TrimStart().StartsWith('{') -or $cfg -isnot [pscustomobject] -or
               ($cfg.port -isnot [int] -and $cfg.port -isnot [long] -and $cfg.port -isnot [string]) -or
               [string]$cfg.port -notmatch '^[0-9]{1,5}\z' -or [int]$cfg.port -lt 1 -or [int]$cfg.port -gt 65535){throw 'port'}
            # Older port-only files do not establish a bind or a player endpoint.
            if(!$cfg.PSObject.Properties['ip']){return @{port=[int]$cfg.port;ip='';localOnly=$false}}
            if($cfg.ip -isnot [string]){throw 'address'}
            $bind=$cfg.ip.Trim()
            if($bind -match '^\[([^\[\]]+:[^\[\]]*)\]\z'){$bind=$Matches[1]}
            if($bind -in 'localhost','localhost.'){return @{port=[int]$cfg.port;ip=$bind;localOnly=$true}}
            $ip=$null
            if($bind -match '[\[\]\s\x00]' -or ![Net.IPAddress]::TryParse($bind,[ref]$ip) -or
                ($ip.AddressFamily -eq 'InterNetwork' -and $ip.ToString() -ne $bind)){throw 'address'}
            if($ip.IsIPv4MappedToIPv6){$ip=$ip.MapToIPv4()}
            return @{port=[int]$cfg.port;ip=$bind;localOnly=[Net.IPAddress]::IsLoopback($ip)}
        }
    }catch{
        if($_.Exception.Data['profileReason']){throw}
        if($stage -eq 'parse'){
            Stop-ProfileRead profile_join_config_invalid 'Join lookup failed. Invalid http.json. Check JSON syntax, the bind address (ip) and the SPT API port (1-65535), then retry Join.'
        }
        $kind=Get-EccLocalFailureKind $_.Exception
        $cause=if($stage -eq 'folder'){'Check the SPT server folder on a fixed local drive and confirm read access.'}
            elseif($kind -eq 'unsafe'){'Choose a local http.json without links or junctions in the SPT installation.'}
            elseif($kind -eq 'denied'){'Windows denied read access to http.json. Check the account running ECC.'}
            else{'Cannot read http.json. Check permissions and file locks.'}
        Stop-ProfileRead "profile_$($stage)_$kind" "Join lookup failed. $cause"
    }
    Stop-ProfileRead profile_join_config_missing 'Join lookup failed. Missing http.json. Check the server folder and config path.'
}
function Get-PlayerJoinInfo($p,$row){
    $game=$games[$row.id]
    # These fields describe the intended configuration only. No listener or external
    # reachability can be established from a launch command or network adapter.
    $publicDisabled=[string]$p.PublicDisabled -in 'true','1' -or [string]$p.PublicEnabled -in 'false','0' -or
        [string]$p.PublicAccess -in 'false','0','disabled'
    $portVerified=$false
    $listed=$true
    $admins=@($p.RconPassword,$p.AdminPassword,$p.TelnetPassword,$p.RestPassword,$p.ApiPassword,$p.ApiToken)
    # Satisfactory itself multiplexes its game and management API on one port.
    # Never substitute a dedicated management-only port for the player endpoint.
    $adminPorts=@($p.RconPort,$p.TelnetPort,$p.RestPort,$p.WebDashboardPort,$p.ControlPanelPort)
    if($row.id -ne 'sf'){$adminPorts+=$p.SatisfactoryApiPort}
    $adminPorts=@($adminPorts|Where-Object {$_ -match '^[1-9][0-9]{0,4}$'}|ForEach-Object {[int]$_})
    function Test-JoinPort($value){
        return "$value" -match '^[1-9][0-9]{0,4}$' -and [int]$value -le 65535
    }
    function Test-JoinPublicIP($value){
        $ip=$null
        return $value -is [string] -and [Net.IPAddress]::TryParse($value,[ref]$ip) -and
            $ip.AddressFamily -eq 'InterNetwork' -and $ip.ToString() -ceq $value -and
            $value -notmatch '^(?:0|10|127|169\.254|172\.(?:1[6-9]|2\d|3[01])|192\.168|100\.(?:6[4-9]|[7-9]\d|1[01]\d|12[0-7])|198\.1[89]|22[4-9]|2[3-5]\d)\.'
    }
    function Read-JoinSetting([string]$key){
        $rows=[regex]::Matches($raw,'(?im)^[ \t]*'+[regex]::Escape($key)+'[ \t]*[=:][ \t]*([^\r\n]*)')
        if($rows.Count -gt 1){throw 'Repeated setting'}
        if($rows.Count){return $rows[0].Groups[1].Value}
    }
    $port=@{mc=25565;pz=16261;hy=5520;vh=2456;pw=8211;sf=7777;dz=26900;spt=6969}[$row.id]
    $edition=[string]$p.EditionId
    $bedrock=$edition -eq 'bed' -or ($row.id -eq 'mc' -and $p.Executable -match '(^|[\\/])bedrock_server\.exe$')
    $editionLookup=$bedrock -or $edition -in 'ase','asa','terraria','rust' -or
        $p.KnownGame -in 'Ark','Terraria','Rust' -or (!$p.KnownGame -and $row.id -in 'ark','terraria','rust')
    if($editionLookup){
        $port=if($bedrock){19132}else{@{terraria=7777;rust=28015;ark=7777}[$row.id]}
    }
    $source='Game default (unverified)'
    foreach($value in $p.ServerPort,$p.GamePort,$p.EccDesktop.port){
        if(Test-JoinPort $value){$port=[int]$value;$source='Profile (unverified)'}
    }
    function Get-JoinAdapters {
        foreach($nic in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()){
            if($nic.OperationalStatus -ne 'Up' -or $nic.NetworkInterfaceType -eq 'Loopback'){continue}
            foreach($u in $nic.GetIPProperties().UnicastAddresses){
                if($u.Address.AddressFamily -eq 'InterNetwork' -and $u.Address.IPAddressToString -notmatch '^(0|169\.254|127|22[4-9]|2[3-5]\d)\.'){$u.Address.IPAddressToString}
            }
        }
    }
    if($editionLookup){
        # Share launch validation. Only project a bounded player port and static labels.
        # Never expose config paths, command text, server credentials or query/admin ports.
        $detail=@{status='Player connection unverified';addresses=@();port=$port;publicHost='';publicPort=$null
            relay=$false;portVerified=$false;publicDisabled=$publicDisabled;localOnly=$false
            joinPassword='Withheld';source="$source. Check the edition and active settings in Verify before sharing."}
        $detail.editionId=if($bedrock){'bed'}elseif($edition -in 'ase','asa','rust','terraria'){$edition}else{$row.id}
        if($port -in $adminPorts){$detail.port=$null}
        try{$plan=Assert-EccEditionIdentity -Profile $p -PassThru}
        catch{return $detail}
        $labels=@{bed='Bedrock server.properties (IPv4)';terraria='Terraria selected configuration'
            rust='Rust server identity and launch settings';ase='ARK Survival Evolved game port';asa='ARK Survival Ascended game port'}
        if(!$plan -or !$labels.ContainsKey([string]$plan.edition) -or [string]$plan.gamePort -notmatch '^[1-9][0-9]{0,4}$' -or [int]$plan.gamePort -gt 65535){return $detail}
        $detail.port=[int]$plan.gamePort
        $detail.editionId=$plan.edition
        if($detail.port -in $adminPorts){
            $detail.port=$null
            $detail.source='The player port conflicts with a management port. Check the active settings.'
            return $detail
        }
        $label=$labels[$plan.edition]
        if($plan.gamePortDefaulted){$label+=' (game default)'}
        if($p.EccDesktop.port -and [string]$p.EccDesktop.port -ne [string]$detail.port){
            $detail.source="$label differs from the profile. Match the game port in Verify. Player access unverified."
            return $detail
        }
        if($p.LaunchArgs -match '(?:(?:^|\s)"?--?|\?)(?:multihome|ip|bind)\b'){
            $detail.source="$label. Check the selected network interface. Player access unverified."
            return $detail
        }
        $detail.source="$label. LAN candidates only. Listener and player access unverified."
        $detail.portVerified=$true
        $detail.localOnly=$plan.bindAddress -match '^(127\.|::1$)'
        if($detail.localOnly){$detail.publicDisabled=$true;$detail.source="$label. Bound to this PC only."}
        $detail.addresses=@(Get-JoinAdapters|Where-Object {!$plan.bindAddress -or $plan.bindAddress -eq '0.0.0.0' -or $_ -eq $plan.bindAddress})
        if(!$detail.publicDisabled -and $detail.portVerified -and $detail.addresses.Count -and (Test-JoinPublicIP $p.PublicIP) -and
            ($null -eq $p.PublicPort -or [string]$p.PublicPort -eq '' -or (Test-JoinPort $p.PublicPort))){
            $mapped=if($p.PublicPort){[int]$p.PublicPort}else{$detail.port}
            if($mapped -notin $adminPorts -and ($mapped -eq $detail.port -or ($mapped -notin $plan.tcp -and $mapped -notin $plan.udp))){
                $detail.publicHost=$p.PublicIP
                $detail.publicPort=$mapped
                $detail.source="$label. Configured address only. Player access unverified."
            }
        }
        return $detail
    }
    $join=$null
    $bind=''
    $external=$p.PublicIP
    $outside=$p.PublicPort
    if($row.id -eq 'spt'){
        $cfg=Read-SptJoinConfig $p
        $status=if($cfg.localOnly){'Local connections only. Review the bind address in http.json before LAN use.'}
            else{'Check the multiplayer mod for player connection details.'}
        $source='SPT http.json API only. No player endpoint verified.'
        if($cfg.localOnly){$source+=' Keep loopback for solo play. Review the bind address (ip) before LAN use.'}
        elseif(!$cfg.ip){$source+=' No bind address (ip) is specified. Confirm the active setting before LAN use.'}
        return @{status=$status;apiOnly=$true;localOnly=$cfg.localOnly;addresses=@();port=$cfg.port
            publicDisabled=$true;relay=$false;portVerified=$false;editionId='spt'
            source=$source;publicHost='';publicPort=$null;joinPassword='Unknown'}
    }
    # Other games can still supply a profile or launch port. Preserve that
    # fallback, but make incomplete config evidence visible even if a later
    # command-line option replaces the displayed source.
    $configHint=''
    $configRead=$false
    $launch=[string]$p.LaunchArgs
    if($row.id -in 'dz','pz'){
        try{$file=Resolve-CredentialConfig $p $game ([ref]$launch)}
        catch{Stop-ProfileRead profile_join_config_invalid 'Join lookup failed. Check the active config, launch arguments and BAT forwarding in Verify.'}
    }
    try{
        if($row.id -in 'mc','pz','dz','pw','hy'){
            if($row.id -eq 'hy'){
                $base=LocalPath $p.FolderPath
                if($p.ConfigRoot){$base=LocalPath $p.ConfigRoot}
                $file=[Ecc.ConfigFiles]::PathFor($base,'config.json')
                if(![IO.File]::Exists($file) -and $base -eq $p.FolderPath){
                    $file=[Ecc.ConfigFiles]::PathFor((LocalPath "$base\Server"),'config.json')
                }
            }elseif($row.id -notin 'dz','pz'){$file=Resolve-CredentialConfig $p $game}
            $raw=[Ecc.ConfigFiles]::Read($file,$null).Text
            $configRead=$true
            if([string]::IsNullOrWhiteSpace($raw) -or $raw.Contains([char]0)){throw 'Empty config'}
            $configured=$null
            switch($row.id){
                mc {
                    if($raw -match '(?m)(?<!\\)(?:\\\\)*\\\r?$|^[ \t]*server-(?:port|ip)[ \t]+(?![ \t=:])'){throw 'Ambiguous properties'}
                    $configured=Read-JoinSetting 'server-port'
                    $bind=([string](Read-JoinSetting 'server-ip')).Trim()
                }
                pz {
                    $configured=Read-JoinSetting 'DefaultPort'
                    $join=Read-JoinSetting 'Password'
                    $admins+=Read-JoinSetting 'RCONPassword'
                    if((Read-JoinSetting 'Public') -eq 'false'){$listed=$false}
                }
                dz {
                    if($raw -match '<!DOCTYPE'){throw 'Unsupported XML'}
                    $xml=[xml]::new();$xml.XmlResolver=$null;$xml.LoadXml($raw)
                    $fields=@{}
                    foreach($node in $xml.SelectNodes('/ServerSettings/property')){
                        $key=$node.GetAttribute('name')
                        if($key -notin 'ServerPort','ServerPassword','ServerVisibility','TelnetPassword','WebDashboardPassword','ControlPanelPassword'){continue}
                        if($fields.ContainsKey($key) -or !$node.HasAttribute('value')){throw 'Invalid server property'}
                        $fields[$key]=$node.GetAttribute('value')
                    }
                    $configured=$fields.ServerPort
                    $join=$fields.ServerPassword
                    $admins+=@($fields.TelnetPassword,$fields.WebDashboardPassword,$fields.ControlPanelPassword)
                    if($fields.ServerVisibility -in '0','1'){$listed=$false}
                }
                pw {
                    $options=Read-JoinSetting 'OptionSettings'
                    if(!$options -or $options.Trim() -notmatch '^\((.*)\)$'){throw 'Missing settings'}
                    $options=$Matches[1]
                    # Preserve offsets while masking quoted fields. Description or admin
                    # text containing a comma must not become a password or address.
                    $masked=[regex]::Replace($options,'"([^"\\]|\\.)*"',{param($m)'_'*$m.Length})
                    if($masked.Contains('"')){throw 'Unbalanced setting'}
                    $fields=@{}
                    foreach($hit in [regex]::Matches($masked,'(?i)(?:^|,)\s*(ServerPassword|AdminPassword|PublicIP|PublicPort)\s*=([^,]*)')){
                        $key=$hit.Groups[1].Value
                        $group=$hit.Groups[2]
                        $value=$options.Substring($group.Index,$group.Length).Trim()
                        if($fields.ContainsKey($key)){throw 'Repeated setting'}
                        if($key -ne 'PublicPort'){
                            if($value -notmatch '^"([^"]*)"$'){throw 'Ambiguous setting'}
                            $value=$Matches[1]
                        }
                        $fields[$key]=$value
                    }
                    $join=$fields.ServerPassword
                    $admins+=$fields.AdminPassword
                    if($fields.ContainsKey('PublicIP')){$external=$fields.PublicIP}
                    if($fields.ContainsKey('PublicPort')){
                        $outside=$fields.PublicPort
                        if(!(Test-JoinPort $outside)){$external=''}
                    }
                }
                hy {
                    if([regex]::Matches($raw,'(?i)"Password"\s*:').Count -gt 1 -or $raw -match '\\u[0-9a-f]{4}[^"]*"\s*:'){throw 'Ambiguous password'}
                    $cfg=$raw|ConvertFrom-Json
                    if($cfg -isnot [pscustomobject]){throw 'Invalid server config'}
                    if($cfg.PSObject.Properties['Password']){$join=$cfg.Password}
                    $admins+=$cfg.AdminPassword
                }
            }
            if($null -ne $configured){
                if(!(Test-JoinPort $configured)){throw 'Invalid game port'}
                $port=[int]$configured;$source='Server config';$portVerified=$true
            }
        }
    }catch{
        $join=$null
        $external='';$outside=$null
        $portVerified=$false
        $configHint=if($configRead){'Game config could not be parsed. Check its syntax in Config Editor.'}
            else{switch(Get-EccLocalFailureKind $_.Exception){
                'missing' {'Game config missing. Verify the saved location after first launch.'}
                'denied' {'Game config access denied. Check read permissions for the account running ECC.'}
                'unsafe' {'Game config path rejected. Select a local folder without links or wildcards.'}
                default {'Game config unreadable. Check file locks and verify the active config.'}
            }}
    }
    $launchSource='Launch options'
    if($row.id -eq 'vh'){
        $mode='unknown'
        $opts=@{}
        $exe=[string]$p.Executable
        try{
            if($exe -match '\.bat\z'){
                # Use the same non-executing resolution as Start, including vendor
                # switches and overrides on launchers that do not forward %*.
                . "$PSScriptRoot\ManagedLauncher.ps1"
                $plan=Get-DesktopSpecialLauncherPlan -Profile $p -PortableRoot $script:Root
                $launch=[string]$plan.EffectiveArguments
                $launchSource=if($p.EccDesktop.launch -eq 'Managed copy'){'Managed copy'}else{'Original script (unverified)'}
                $port=2456
                $join=$null
            }elseif($exe -and $exe -notmatch '(^|[\\/])valheim_server\.exe$'){throw 'Unknown launcher'}
            if($launch -match '[\r\n\x00]|\\"' -or ($launch.Split('"').Length % 2) -eq 0){throw 'Ambiguous quoting'}
            # Read whole options. A server name or password may itself contain switch text.
            $tokens=[Ecc.LaunchTokens]::Tokenize($launch)
            for($i=0;$i -lt $tokens.Length;$i++){
                $token=$tokens[$i]
                if($token -match '^"?[-/]+crossplay\b'){
                    if($token -ne '-crossplay' -or $opts.crossplay){throw 'Ambiguous crossplay'}
                    $opts.crossplay=$true
                }elseif($token -match '^-(name|world|password|public|-?(?:server-)?port)(?:=(.*))?$'){
                    $key=$Matches[1]
                    $value=$Matches[2]
                    if($key -like '*port'){$key='port'}
                    if($opts.ContainsKey($key)){throw 'Repeated option'}
                    if($null -eq $value){
                        $i++
                        if($i -ge $tokens.Length -or $tokens[$i] -match '^-'){throw 'Missing value'}
                        $value=$tokens[$i]
                    }
                    $opts[$key]=$value.Trim('"')
                }
            }
            if($opts.ContainsKey('public') -and $opts.public -notin '0','1'){throw 'Invalid listing option'}
            $listed=$opts.public -ne '0'
            if($opts.ContainsKey('port')){
                if(!(Test-JoinPort $opts.port)){throw 'Invalid game port'}
                $port=[int]$opts.port;$source=$launchSource;$portVerified=$true
            }
            elseif($exe -match '\.(bat|cmd)$'){$source="$launchSource - default port (unverified)"}
            if($opts.ContainsKey('password')){$join=$opts.password}
            if($exe){$mode=if($opts.crossplay){'crossplay'}else{'steam'}}
        }catch{
            $join=$port=$null
            $source='Cannot confirm the server command. Review the selected launcher and arguments in Profiles.'
        }
        $launch=''
    }
    if($row.id -in 'pw','rust' -and $p.Executable -match '\.(bat|cmd)$' -and $p.EccDesktop.launch -ne 'Managed copy'){
        # Only inspect a single literal server command. Never execute a script or expand variables.
        $launch=''
        $join=$port=$outside=$null
        $source='Original script unresolved. Check the actual server command.'
        try{
            $path=[Ecc.ConfigFiles]::PathFor((LocalPath $p.FolderPath),$p.Executable)
            $scriptText=[Ecc.ConfigFiles]::Read($path,$null).Text -replace '[ \t]+\^\r?\n[ \t]*',' '
            $program=@{pw='PalServer';rust='RustDedicated'}[$row.id]
            $commands=[regex]::Matches($scriptText,'(?im)^[ \t]*@?(?:start[ \t]+(?:"[^"]*"[ \t]+)?(?:/[\w]+[ \t]+)*)?"?(?:\.\\)?'+$program+'(?:\.exe)?"?[ \t]+([^\r\n]*)')
            if($commands.Count -eq 1 -and $commands[0].Groups[1].Value -notmatch '[%!^&|<>]'){
                $launch=$commands[0].Groups[1].Value
                $launchSource='Original script (unverified)'
            }
        }catch{ $source='Original script unreadable. Check the launcher path and permissions.' }
    }
    # Parse whole options so text inside another option's quoted value cannot
    # override an endpoint. Only accepted player options may supply a game port.
    if($row.id -ne 'vh'){
        try{
            if($launch.Length -gt 8192 -or $launch -match '[\x00-\x1f]|\\"' -or ($launch.Split('"').Length % 2) -eq 0){throw 'Ambiguous arguments'}
            $tokens=[Ecc.LaunchTokens]::Tokenize($launch)
            $options=@{}
            for($i=0;$i -lt $tokens.Length;$i++){
                $token=$tokens[$i]
                if($token -notmatch '^(?:--?(port|server-port|ip|bind|b|host|server-ip|multihome|publicip|publicport)|\+(server\.port))(?:=(.*))?$'){continue}
                $key=$Matches[1]+$Matches[2]
                $value=$Matches[3]
                if($null -eq $value){
                    $i++
                    if($i -ge $tokens.Length -or $tokens[$i] -match '^[-+]'){throw 'Missing option value'}
                    $value=$tokens[$i]
                }
                $value=$value.Trim('"')
                if(!$value){throw 'Empty option'}
                if($key -in 'publicip','publicport'){
                    if($row.id -ne 'pw'){continue}
                }elseif($key -in 'bind','b' -and $row.id -eq 'hy'){
                    if($value -match '^(?:\[([0-9a-f:]+)\]|([a-z0-9.-]+)):(\d+)$'){
                        if($options.ContainsKey('bind')){throw 'Repeated bind'}
                        $options.bind=$Matches[1]+$Matches[2]
                        $value=$Matches[3]
                    }
                    $key='port'
                }elseif($key -in 'port','server-port','server.port'){
                    if($row.id -eq 'hy' -or ($key -eq 'server.port') -ne ($row.id -eq 'rust')){throw 'Check the game port option'}
                    $key='port'
                }else{$key='bind'}
                if($options.ContainsKey($key)){throw 'Repeated option'}
                $options[$key]=$value
            }
            if($options.port){
                if(!(Test-JoinPort $options.port) -or ($portVerified -and $port -ne [int]$options.port)){throw 'Conflicting game ports'}
                $port=[int]$options.port;$source=$launchSource
                $portVerified=$row.id -in 'pw','sf','hy','dz','pz','mc','rust' -and $launchSource -ne 'Original script (unverified)'
            }
            if($options.bind){
                if($bind -and $bind -ne $options.bind){throw 'Conflicting interfaces'}
                $bind=$options.bind
            }
            if($options.publicip){$external=$options.publicip}
            if($options.publicport){$outside=$options.publicport}
            if($p.Executable -match '\.(bat|cmd|lnk)$' -and $row.id -notin 'dz','pz'){
                $portVerified=$false;$join=$null
                $configHint='Check the effective server command before sharing.'
            }
        }catch{
            $join=$port=$null
            $portVerified=$false
            $source='Ambiguous launch settings. Check the player port and network interface.'
        }
    }
    # A known direct launcher can use its documented default when no contrary
    # override or unreadable settings exist. A profile number alone never suffices.
    if(!$portVerified -and !$configHint -and $port){
        $defaults=@{vh=2456;hy=5520;pw=8211;sf=7777}
        $direct=@{vh='valheim_server.exe';hy='HytaleServer.jar';pw='PalServer.exe';sf='FactoryServer.exe'}
        if($defaults.ContainsKey($row.id) -and $port -eq $defaults[$row.id] -and
            ([string]$p.Executable -split '[\\/]')[-1] -eq $direct[$row.id]){
            $portVerified=$true
            $source='Direct launcher default. Listener unverified.'
        }
    }
    if($configHint){$source+=" - $configHint"}
    if($port -and $port -in $adminPorts){
        $port=$null;$join=$null
        $source='The player port conflicts with a management port. Check the active settings.'
    }
    if(!(Test-JoinPort $port)){$port=$null;$portVerified=$false}
    if($configHint -or ($row.id -eq 'vh' -and $mode -eq 'unknown')){$portVerified=$false}
    $relay=$row.id -eq 'vh' -and $mode -eq 'crossplay'
    $localOnly=$bind -match '^(?:localhost|127\..*|::1|::ffff:127\..*)$'
    $publicDisabled=$publicDisabled -or $localOnly -or !$listed
    $ips=@()
    if($portVerified -and !$relay -and !$localOnly){
        $ips=@(Get-JoinAdapters|Where-Object {!$bind -or $bind -eq '0.0.0.0' -or $_ -eq $bind}|Select-Object -Unique)
    }
    if($null -eq $outside -or [string]$outside -eq ''){$outside=$port}
    if(!$portVerified -or $publicDisabled -or (!$relay -and !$ips.Count) -or !(Test-JoinPublicIP $external) -or !(Test-JoinPort $outside) -or [int]$outside -in $adminPorts){
        $external='';$outside=$null
    }
    $password=if($row.id -eq 'mc'){'No native password'}
        elseif(!$portVerified -or $join -isnot [string] -or $join.Length -gt 256 -or $join -match '[\p{Cc}]'){'Unknown'}
        elseif(!$join){'None'}elseif($join.Trim() -in @($admins|ForEach-Object {([string]$_).Trim()})){'Withheld'}else{$join}
    $detail=@{status='Player connection details read';addresses=$ips;port=$port;source=$source;publicHost=$external;publicPort=$outside;joinPassword=$password
        publicDisabled=$publicDisabled;localOnly=$localOnly;relay=$relay;listed=$listed;portVerified=$portVerified;editionId=$row.id}
    if($row.id -eq 'vh'){$detail.valheimMode=$mode}
    return $detail
}
function UpdateProfile($request){
    $patch=if($Action -eq 'Update'){$request.changes}else{@{maintenance=$true}}
    if($request.prefix -isnot [string] -or $request.revision -isnot [string] -or $request.id -isnot [string] -or
       $patch -isnot [Collections.IDictionary] -or !$patch.Count){Fail 'Expected a saved profile and edited fields.'}
    $target=@{Prefix=$request.prefix}
    if(![IO.Directory]::Exists($dir)){Fail 'Profile folder missing. Reload profiles.'}
    # A caller can keep stdin open after startup while another profile changes.
    Assert-EccPortableStorage $Root
    try{$lock=[IO.File]::Open((LocalPath (Join-Path $dir '.ecc-create.lock')),'OpenOrCreate','ReadWrite','None')}
    catch{
        # Sharing and lock violations are transient. Do not advise waiting for
        # permanent failures such as denied access or a missing profile store.
        if($Action -in 'Verify','Join' -and ($_.Exception.GetBaseException().HResult -band 0xffff) -in 32,33){
            Stop-ProfileRead profile_busy 'The profile reader is busy. Wait for the current profile operation to finish and retry.'
        }
        throw
    }
    try{
        $issues=[Collections.Generic.List[object]]::new()
        $rows=@(ReadProfiles $target $issues)
        $row=$target.Row
        if(!$row -or ![string]::Equals($row.id,$request.id,[StringComparison]::Ordinal) -or
            ![string]::Equals($row.revision,$request.revision,[StringComparison]::Ordinal) -or
            ($Action -notin 'Join','Verify' -and ![string]::Equals($row.prefix,$request.prefix,[StringComparison]::Ordinal))){
            if($Action -eq 'Join'){Stop-ProfileRead profile_changed 'Join lookup failed. Profile changed or disappeared. Reload profiles before retrying.'}
            if($Action -eq 'Verify'){Stop-ProfileRead profile_changed 'Profile changed or disappeared. Reload profiles before verifying.'}
            Fail 'Profile changed or disappeared. Reload profiles before saving.'
        }
        # An imported profile can name a client even if no launcher field is being edited.
        # Keep Remove and the corrective Update available for a bad selection.
        if($Action -in 'Join','Verify' -or ($Action -in 'Launcher','Credentials' -and $request.mode -in 'apply','rescan')){
            $saved=$target.Profile
            if($saved.FolderPath -and $saved.Executable){
                try{
                    Assert-EccDesktopServerFiles (LocalPath $saved.FolderPath) $saved.Executable $saved.KnownGame {param($path) LocalPath $path}
                    Assert-EccEditionIdentity -Profile $saved -Launch:($Action -eq 'Verify')
                }
                catch [IO.InvalidDataException]{
                    if($Action -eq 'Verify'){
                        $finding=@{severity='blocked';action='launcher';message=$_.Exception.Message}
                        return @{ok=$true;profile=$row;detail=@{severity='blocked';status='blocked';message=$finding.message;findings=@($finding);notes=@()}}
                    }
                    throw
                }
            }
        }
        if($Action -eq 'Join'){
            $lock.Dispose()
            . "$PSScriptRoot\LocalGuards.ps1"
            . "$PSScriptRoot\Credentials.ps1"
            . "$PSScriptRoot\ProfileVerification.ps1"
            $detail=Get-PlayerJoinInfo $target.Profile $row
            $detail.requirements=Get-EccJoinRequirements $target.Profile $row
            return @{ok=$true;profile=$row;detail=$detail}
        }
        if($Action -eq 'Verify'){
            $lock.Dispose()
            . "$PSScriptRoot\LocalGuards.ps1"
            . "$PSScriptRoot\ProfileVerification.ps1"
            $detail=Invoke-DesktopVerification $target.Profile $row $request.mode
            $result=@{ok=$true;profile=$row;detail=$detail}
            # Verification itself finished. Keep every repair in the UI and
            # promote only the first blocked path to one correlated incident.
            # Expected first-run files, optional routes and mismatches are not
            # failed worker calls and must not generate Program errors.
            foreach($item in $detail.findings){
                if($item.severity -eq 'blocked' -and $item.reason){$result.profileReason=$item.reason;break}
            }
            return $result
        }
        if($Action -in 'Remove','Rename'){
            . "$PSScriptRoot\ProfileIdentity.ps1"
            if($Action -eq 'Remove'){
                $removeFolder=$dir
                $removeTarget=$target
                Assert-ProfileDetached -Prefix $row.prefix -Commit {
                    Assert-CurrentProfileSource $removeTarget
                    [void][Ecc.ConfigFiles]::Remove($removeFolder,$removeTarget.Source,$removeTarget.Row.revision,$null)
                }
                return @{ok=$true;removed=$true}
            }
            if($issues.Count){Fail 'Resolve profile issues before changing the prefix.'}
            if($request.newPrefix -isnot [string] -or $request.newPrefix -cnotmatch '^[A-Z0-9]{1,12}\z' -or $rows.prefix -contains $request.newPrefix){
                Fail 'Choose a unique uppercase alphanumeric prefix of 1 to 12 characters.'
            }
            Assert-FreePrefix $request.newPrefix
            $p=$target.Profile
            $p.Prefix=$request.newPrefix
            $renameData=$p
            $renameTarget=$target
            $commit={CommitProfile $renameData $renameTarget}
            $saved=Update-ProfileIdentity -Old $row.prefix -New $request.newPrefix -Commit $commit
            return @{ok=$true;profile=$saved}
        }
        # Merge only editable keys into the full disk profile, never a browser snapshot.
        $p=$target.Profile
        if(!$p.ContainsKey('EccDesktop')){$p.EccDesktop=@{}}
        if($p.EccDesktop -isnot [Collections.IDictionary]){Fail 'Invalid desktop metadata.'}
        $dormant=$row.id -eq 'pz' -and (Test-DormantPzHeap $p)
        if($Action -in 'Launcher','Credentials'){
            $pendingCopy=@{}
            if($Action -ne 'Credentials' -or $request.mode -ne 'inspect'){Assert-DesktopRestPolicy $p}
            . "$PSScriptRoot\LocalGuards.ps1"
            if($Action -eq 'Launcher'){
                if($request.mode -cnotin 'inspect','apply','restore'){Fail 'Unknown launcher operation.'}
                if($dormant -and $request.mode -in 'inspect','apply'){$p.MinRamGB=$null;$p.MaxRamGB=$null}
                . "$PSScriptRoot\ManagedLauncher.ps1"
                $detail=Invoke-DesktopLauncher -Profile $p -Operation $request.mode -PendingCopy $pendingCopy
                $changed=$request.mode -ne 'inspect'
            }else{
                if($request.mode -cnotin 'inspect','apply','rescan' -or $request.protocol -cne $row.protocol){Fail 'Save the connection route before credential setup.'}
                . "$PSScriptRoot\Credentials.ps1"
                $request.remote=$row.remote
                $detail=Invoke-DesktopCredentials $p $request
                $changed=$detail.changed
                if($changed -and $row.id -eq 'pw' -and $row.protocol -eq 'REST' -and $p.EccDesktop.autoPalArgs -ceq (Get-PalArgumentHash $p.LaunchArgs)){
                    Sync-PalworldArguments $p
                }
            }
            if($changed){
                if($Action -eq 'Credentials' -and $detail.fileReady){$p.EccDesktop.waiting=$false}
                try{$row=CommitProfile $p $target}
                catch{
                    if($pendingCopy.batch){
                        # A replacement can succeed before verification fails.
                        # Keep the BAT unless the old profile is still pinned and unchanged.
                        try{$discarded=$pendingCopy.batch.DiscardIfProfileUnchanged($dir,$target.Source,$target.Row.revision)}
                        catch{$discarded=$false}
                        if(!$discarded){Fail 'Launcher save could not be confirmed. ECC retained the copy. Reload the profile and verify its launcher.'}
                    }
                    if($Action -eq 'Credentials' -and $detail.fileReady -and $request.mode -eq 'apply'){
                        Fail 'Server config saved but profile save could not be confirmed. Reload profiles and use Rescan & import.'
                    }
                    throw
                }finally{
                    if($pendingCopy.batch){$pendingCopy.batch.Dispose()}
                }
            }
            return @{ok=$true;profile=$row;detail=$detail}
        }
        if($patch.ContainsKey('ascendedMods')){
            if($Action -cne 'Update' -or $row.id -cne 'ark' -or $p.EditionId -cne 'asa' -or
               $patch.Count -ne 1 -or $patch.Keys -cnotcontains 'ascendedMods'){
                Fail 'Select only the reviewed Ascended mod change for this profile.'
            }
            . "$PSScriptRoot\LocalGuards.ps1"
            Assert-EccDesktopServerFiles (LocalPath $p.FolderPath) $p.Executable $p.KnownGame {param($path) LocalPath $path}
            $null=Assert-EccEditionIdentity -Profile $p -PassThru
            Set-EccAscendedModSelection $p $row.revision $patch.ascendedMods
            $p.LaunchArgState=Build-LaunchArgState -GameName Ark -LaunchArgs $p.LaunchArgs
            $null=Assert-EccEditionIdentity -Profile $p -PassThru
            return CommitProfile $p $target
        }
        if($p.EccDesktop.managedLauncher -and ($patch.ContainsKey('directory') -or $patch.ContainsKey('executable') -or ($patch.ContainsKey('launch') -and $patch.launch -ne 'Managed copy'))){
            Fail 'Restore the vendor launcher before changing the source or folder.'
        }
        $numbers=$limits.Clone()
        if($p.KnownGame -eq 'Valheim'){$numbers.port=65534}
        $numbers.ram=512
        $numbers.minRam=512
        $numbers.remote=65535
        foreach($field in $patch.Keys){
            $value=$patch[$field]
            if($field -cin $editableAdvanced){
                Set-AdvancedField $p $row $field $value
            }elseif($field -cin $flags){
                if($value -isnot [bool]){Fail 'Invalid profile switch.'}
                if($field -eq 'backup' -and $value){Fail 'ECC no longer creates game backups.'}
            }elseif($field -cin $numbers.Keys){
                if($field -in 'ram','minRam','remote' -and $value -is [string] -and $value -eq ''){continue}
                $min=if($field -in 'warning','retries','idleFirst','idleEmpty','restartDelay'){0}else{1}
                if(($value -isnot [int] -and $value -isnot [long]) -or $value -lt $min -or $value -gt $numbers[$field]){
                    Fail "Invalid profile number: $field."
                }
            }elseif($field -cnotin 'profile','directory','executable','args','priority','launch','protocol','address','config' -or
                $value -isnot [string] -or $value.Length -gt 4096 -or $value -match '[\x00-\x1f]'){
                Fail 'Unknown or invalid profile field.'
            }
        }
        if($patch.ContainsKey('profile')){
            $name=$patch.profile.Trim()
            if($issues.Count -and $name -ne $row.profile){Fail 'Resolve profile issues before renaming.'}
            if(!$name -or $name.Length -gt 28 -or $name -match '[\[\]]|^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)'){Fail 'Choose another profile name.'}
            if($rows.Where({$_.prefix -ne $row.prefix -and $_.profile -eq $name}).Count){Fail 'Another profile uses that name.'}
            $p.GameName=$name
        }
        if($patch.ContainsKey('directory')){
            $folder=LocalPath $patch.directory
            if(![IO.Directory]::Exists($folder) -or $folder -match '%|^[A-Z]:\\$'){Fail 'Choose a specific existing local server folder.'}
            $p.FolderPath=$folder
        }
        if($patch.ContainsKey('config') -or ($patch.ContainsKey('directory') -and $row.config)){
            $path=if($patch.ContainsKey('config')){$patch.config}else{$row.config}
            $previous=$p.ConfigRoot
            if($path){
                $full=LocalPath ([IO.Path]::Combine($p.FolderPath,$path))
                $p.ConfigRoot=[IO.Path]::GetDirectoryName($full)
            }else{$p.ConfigRoot=''}
            $p.ConfigRoots=[string[]]@($p.ConfigRoot; $p.ConfigRoots | Where-Object {$_ -and $_ -ne $previous -and $_ -ne $p.ConfigRoot})
        }
        if($patch.ContainsKey('executable')){
            if(!$patch.executable.Trim()){Fail 'Enter a launch file.'}
            $p.Executable=$patch.executable
        }
        if($p.FolderPath -and $p.Executable){
            Assert-EccDesktopServerFiles (LocalPath $p.FolderPath) $p.Executable $p.KnownGame {param($path) LocalPath $path}
        }
        if($patch.ContainsKey('args')){
            if($row.id -eq 'vh' -and ![string]::Equals([string]$p.LaunchArgs,$patch.args,[StringComparison]::Ordinal)){
                $p.EccDesktop.overrideArgs=$true
            }
            $p.LaunchArgs=$patch.args
            $p.LaunchArgState=Build-LaunchArgState -GameName $games[$row.id] -LaunchArgs $patch.args
            $p.EccDesktop.argsVisible=$true
        }
        if($patch.ContainsKey('priority')){
            if(!$priorityNames.ContainsKey($patch.priority)){Fail 'Invalid priority.'}
            $p.ProcessPriority=$priorityNames[$patch.priority]
        }
        if($patch.ContainsKey('launch') -and $patch.launch -notin 'Managed copy','Original','Manual'){Fail 'Invalid launcher mode.'}
        foreach($field in $policyFields.Keys){
            if($patch.ContainsKey($field)){$p[$policyFields[$field]]=[int]$patch[$field]}
        }
        if($patch.ContainsKey('auto')){$p.EnableAutoRestart=$patch.auto}
        if($patch.ContainsKey('retries')){$p.MaxRestartsPerHour=$patch.retries}
        foreach($field in $extras){
            if($patch.ContainsKey($field)){$p.EccDesktop[$field]=$patch[$field]}
        }
        Set-DesktopHeap $p $patch $dormant
        $state=$p.EccDesktop
        if($row.id -eq 'pw' -and $state.autoPalArgs){
            if($patch.ContainsKey('args') -or (Get-PalArgumentHash $p.LaunchArgs) -cne $state.autoPalArgs){
                $state.Remove('autoPalArgs')
            }elseif($patch.ContainsKey('port') -or $patch.ContainsKey('capacity')){
                Sync-PalworldArguments $p
            }
        }
        if($p.EnableAutoRestart -and $null -ne $state.restart -and $state.warning -ge $state.restart){Fail 'Warning must be shorter than the restart interval.'}
        if($patch.ContainsKey('protocol') -or $patch.ContainsKey('address') -or $patch.ContainsKey('remote')){
            # Classic imports have no desktop metadata. Keep the displayed endpoint on partial edits.
            foreach($field in 'protocol','address','remote'){
                if(!$state.Contains($field) -and $row.Contains($field)){$state[$field]=$row[$field]}
            }
            if(!$state.protocol){Fail 'Select a command protocol before changing the connection.'}
            $route=@{'RCON'='Rcon';'Telnet'='Telnet';'HTTPS API'='SatisfactoryApi';'REST'='Rest'}[$state.protocol]
            if($route){
                if(!$state.remote -or !([string]$state.address).Trim() -or $state.address -match '[@/?#\\]'){Fail 'Enter a host or IP address and port without a URL or credentials.'}
                $p[$route+'Port']=$state.remote
                $p[$route+'Host']=$state.address
                if($row.id -eq 'pw' -and $route -eq 'Rest' -and $state.autoPalArgs){Sync-PalworldArguments $p}
            }elseif($state.protocol -notin 'Disabled','Console'){Fail 'Unknown command protocol.'}
        }
        if($patch.ContainsKey('executable') -or $patch.ContainsKey('directory') -or $patch.ContainsKey('args')){
            $p.EccDesktop.Remove('ascendedMods')
            Assert-EccEditionIdentity -Profile $p -Bind:($patch.ContainsKey('executable'))
        }
        if($p.StopMethod -eq 'manual' -and $p.EnableAutoRestart -and ($patch.ContainsKey('auto') -or $patch.ContainsKey('StopMethod'))){
            Fail 'Disable automatic restart when using manual shutdown.'
        }
        if($patch.ContainsKey('StopMethod') -and ($p.KnownGame -in 'Ark','Rust','Terraria' -or $p.EditionId -eq 'bed') -and $p.StopMethod -notin 'manual','stdin'){
            Fail 'Select a graceful console stop or manual ARK shutdown. Forced shutdown is unavailable.'
        }
        CommitProfile $p $target
    }finally{$lock.Dispose()}
}
try{
    $Root=LocalPath $Root
    $dir=LocalPath (Join-Path $Root 'Profiles')
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    $compiled=Join-Path $PSScriptRoot 'Host\bin\Portable\Ecc.ProfileTypes.dll'
    if([IO.File]::Exists($compiled)){
        [void][Reflection.Assembly]::LoadFrom($compiled)
    }
    if(!('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $modules 'ConfigFiles.cs')}
    $manager=Import-Module (Join-Path $modules 'ProfileManager.psm1') -PassThru -DisableNameChecking
    $templates=@{}
    $catalog=ConvertTo-Hashtable -Object ([IO.File]::ReadAllText((Join-Path (Split-Path $PSScriptRoot) 'Config\DefaultProfileTemplates.json'))|ConvertFrom-Json)
    foreach($template in $catalog.Values){
        $known=Resolve-KnownGame -FolderName $template.GameName
        foreach($k in $games.Keys){if($known -and $games[$k] -eq $known){$templates[$k]=$template}}
    }
    # These three games ship in ProfileManager only. New-GameProfile applies their launch and save settings.
    foreach($k in 'terraria','rust','ark'){
        if($templates.ContainsKey($k)){continue}
        $legacy=& $manager {param($name) $script:KnownGames[$name]} $games[$k]
        if($legacy){$templates[$k]=@{GameName=$games[$k];Prefix=$legacy.Prefix;Executable=$legacy.ExeHints[0]}}
    }
    if($templates.Count -ne $games.Count-1){Fail 'The default profile catalog is incomplete.'}
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
    switch($Action){
        {$_ -in 'Refresh','List'} {
            $issues=[Collections.Generic.List[object]]::new()
            $reply=@{ok=$true;profiles=@(ReadProfiles -Issues $issues);issues=$issues}
            if($Action -eq 'List'){$reply.defaults=@(ReadDefaults)}
        }
        Defaults {$reply=@{ok=$true;profiles=@(ReadDefaults)}}
        InspectSetup {
            $inputObject=[Console]::In.ReadToEnd().Trim([char]0xfeff)|ConvertFrom-Json
            $reply=@{ok=$true;detail=(Inspect-Setup $inputObject)}
        }
        CheckLauncher {
            $d=ConvertTo-Hashtable -Object ([Console]::In.ReadToEnd()|ConvertFrom-Json)
            if($d.id -isnot [string] -or !$games.Contains($d.id) -or $d.executable -isnot [string] -or $d.directory -isnot [string]){Fail 'Check the game, server folder and launch file.'}
            $folder=LocalPath $d.directory
            if(![IO.Directory]::Exists($folder) -or $folder.Length -le 3){Fail 'Choose an existing local server folder.'}
            Assert-EccDesktopServerFiles $folder $d.executable $games[$d.id] {param($path) LocalPath $path}
            Assert-EccEditionIdentity -Profile @{FolderPath=$folder;Executable=$d.executable;KnownGame=$games[$d.id]}
            $reply=@{ok=$true}
        }
        Recoveries {$reply=Invoke-Recovery $null}
        Restore {
            $d=ConvertTo-Hashtable -Object ([Console]::In.ReadToEnd()|ConvertFrom-Json)
            $reply=Invoke-Recovery $d
        }
        Create {
            $d=ConvertTo-Hashtable -Object ([Console]::In.ReadToEnd() | ConvertFrom-Json)
            $reply=@{ok=$true;profile=(CreateProfile $d)}
        }
        {$_ -in 'Launcher','Credentials','Verify','Join','Rename','Remove'} {
            $payload=[Console]::In.ReadToEnd().Trim([char]0xfeff)
            $decoded=$payload|ConvertFrom-Json
            $d=ConvertTo-Hashtable -Object $decoded
            $reply=UpdateProfile $d
        }
        Update {
            $d=ConvertTo-Hashtable -Object ([Console]::In.ReadToEnd() | ConvertFrom-Json)
            $reply=@{ok=$true;profile=(UpdateProfile $d)}
        }
    }
}catch{
    if($Action -in 'Verify','Join'){
        $code=$_.Exception.Data['profileReason']
        if($code){
            $reply=@{ok=$false;profileReason=$code;error=$_.Exception.Message}
        }else{
            $reply=@{ok=$false;profileReason='profile_unavailable';error='The profile could not be read. Check the profile files and folder permissions, then refresh Profiles.'}
        }
    }else{
        $message=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{
            $lines=([regex]::Matches($_.ScriptStackTrace,'line (\d+)')|ForEach-Object {$_.Groups[1].Value}) -join '/'
            "Profile $Action failed. Check the profile files and folder permissions. ($($_.Exception.GetBaseException().GetType().Name), lines $lines)"
        }
        $reply=@{ok=$false;error=$message}
    }
}
$reply.work=$script:eccWork
$reply.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$reply.setupMs=$eccSetupMs
$json=ConvertTo-Json -InputObject $reply -Depth 8 -Compress
[Console]::WriteLine($json)
