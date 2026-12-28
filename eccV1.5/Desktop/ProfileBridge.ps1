[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('List','Refresh','Defaults','CheckLauncher','Create','Update','Launcher','Credentials','Verify','Join','Remove','Rename','Recoveries','Restore')][string]$Action,
    [Parameter(Mandatory)][string]$Root
)
# One local request per process. Keep module output, console diagnostics and secret fields off the wire.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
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
        if($item.Exists -and ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){Fail 'Select a local folder without links or junctions.'}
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
            SaveMethod {if($value -notin 'none','rest','stdin','SatisfactoryApi'){Fail 'Unsupported save method.'}}
            StopMethod {if($value -notin 'stdin','processKill','processName','SatisfactoryApi'){Fail 'Unsupported stop method.'}}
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
        $d.profile=$p.GameName
        $d.directory=$p.FolderPath
        Add-AdvancedFields $p $d
        if($p.EccDesktop -is [Collections.IDictionary]){
            foreach($field in $extras){
                $value=$p.EccDesktop[$field]
                if($value -is [string] -or $value -is [int] -or $value -is [long] -or $value -is [bool]){$d[$field]=$value}
            }
        }
    }
    # Don't expose arbitrary imported launcher text or credentials to the web preview.
    if(($Defaults -or ($p.EccDesktop -and $p.EccDesktop.argsVisible -eq $true)) -and !(Test-PrivateArguments $p)){$d.args=[string]$p.LaunchArgs}
    if($d.address -match '[@/?#\\]'){$d.address=''}
    foreach($field in $policyFields.Keys){
        $v=$p[$policyFields[$field]]
        if($null -ne $v){$d[$field]=[int]$v}
    }
    return $d
}
function ReadProfiles {
    param($Target,$Issues,$Sources)
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $seen=@{}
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
            $read=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$read.Text.TrimStart().StartsWith('{')){Fail $reason}
            $p=ConvertTo-Hashtable -Object ($read.Text|ConvertFrom-Json)
            if($Target -and $p.Prefix -is [string] -and $p.Prefix -eq $Target.Prefix){$matchesTarget++}
            $reason='Invalid profile name, prefix or settings.'
            if($p.GameName -isnot [string] -or !$p.GameName.Trim() -or $p.Prefix -isnot [string] -or $p.Prefix -notmatch '^[a-z0-9_-]{1,32}\z'){Fail $reason}
            & $manager {param($profile) _AssertProfileStructure $profile; _NormalizeProfileSchema $profile} $p
            $reason='Command definitions failed the profile safety check.'
            Test-ProfileSafety -Profile $p | Out-Null
            $row=Project $p
            $row.revision=$read.Hash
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
        if($null -ne $Sources){$Sources[$row.prefix]=$file.Name}
        if($Target -and $Target.Prefix -eq $row.prefix){
            $Target.Source=$file.Name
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
    $lock=[IO.File]::Open((Join-Path $dir '.ecc-create.lock'),'OpenOrCreate','ReadWrite','None')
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
                if($current.id -cne $info.id -or $sources[$info.prefix] -ne $entry.Source){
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
            if($request[$key] -isnot [string] -or $info[$key] -cne $request[$key]){Fail 'Profile changed. Refresh recovery copies before restoring.'}
        }
        if($info.blocked){Fail $info.blocked}
        $file=[IO.FileInfo]::new($entry.File)
        if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){Fail 'Invalid recovery copy.'}
        $read=[Ecc.ConfigFiles]::Read($entry.File,$null)
        if($read.Hash -cne $entry.Hash){Fail 'Recovery copy changed. Refresh and retry.'}
        $p=ConvertTo-Hashtable -Object ($read.Text|ConvertFrom-Json)
        & $manager {param($profile) _NormalizeProfileSchema $profile} $p
        $row=Project $p
        # Keep unknown fields and private settings. A replacement creates a fresh verified backup.
        if($info.revision){
            $saved=[Ecc.ConfigFiles]::Save($dir,$entry.Source,$read.Text,$info.revision,$read.CodePage,$read.Bom,$null)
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
function CreateProfile($d){
    foreach($field in $policyFields.Keys){
        if(!$d.ContainsKey($field)){$d[$field]=if($field -eq 'restartDelay'){10}else{0}}
    }
    if(!$d.ContainsKey('useIntervals')){$d.useIntervals=$false}
    $limits=$limits.Clone()
    foreach($field in 'id','profile','prefix','directory','config','executable','args','launch','priority','protocol','address'){
        if($d[$field] -isnot [string] -or $d[$field].Length -gt 4096 -or $d[$field] -match '[\x00-\x1f]'){Fail "Invalid profile field: $field."}
    }
    if(!$games.Contains($d.id) -or $d.prefix -cnotmatch '^[A-Z0-9]{1,12}$'){Fail 'Select a valid game and uppercase alphanumeric prefix.'}
    $d.profile=$d.profile.Trim()
    if(!$d.profile -or $d.profile.Length -gt 28 -or $d.profile -match '[\[\]]|^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)'){Fail 'Choose another profile name.'}
    if(!$d.executable.Trim() -or !$priorityNames.ContainsKey($d.priority) -or $d.launch -notin 'Managed copy','Original','Manual'){Fail 'Check launcher settings.'}
    foreach($field in $flags){if($d[$field] -isnot [bool]){Fail "Invalid switch: $field."}}
    if($d.ram -ne ''){$limits.ram=512}
    $protocol=@{'RCON'='Rcon';'Telnet'='Telnet';'HTTPS API'='SatisfactoryApi';'REST'='Rest'}[$d.protocol]
    if($protocol){
        if(!$d.address.Trim() -or $d.address -match '[@/?#\\]'){Fail 'Enter a host or IP address without a URL or credentials.'}
        $limits.remote=65535
    }elseif($d.protocol -notin 'Console','Disabled'){Fail 'Unknown protocol.'}
    else{$d.remote=''}
    foreach($field in $limits.Keys){
        $min=if($field -in 'warning','retries','idleFirst','idleEmpty','restartDelay'){0}else{1}
        if([string]$d[$field] -notmatch '^\d{1,10}$' -or [int]$d[$field] -lt $min -or [int]$d[$field] -gt $limits[$field]){Fail "Invalid profile number: $field."}
        $d[$field]=[int]$d[$field]
    }
    if($d.auto -and $d.warning -ge $d.restart){Fail 'Warning must be shorter than the restart interval.'}
    $folder=LocalPath $d.directory
    if(![IO.Directory]::Exists($folder) -or $folder -match '%|^[A-Z]:\\$'){Fail 'Choose a specific existing local server folder.'}
    Assert-EccDesktopServerFiles $folder $d.executable $games[$d.id] {param($path) LocalPath $path}
    if($d.config){
        $config=LocalPath ([IO.Path]::Combine($folder,$d.config))
        $configRoot=[IO.Path]::GetDirectoryName($config)
    }
    [void][IO.Directory]::CreateDirectory($dir)
    $lock=[IO.File]::Open((Join-Path $dir '.ecc-create.lock'),'OpenOrCreate','ReadWrite','None')
    try{
        $rows=@(ReadProfiles)
        if($rows.prefix -contains $d.prefix){Fail 'Another profile uses this prefix.'}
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
        $explicitExe=(!$key -or $d.overrideExecutable -ne $false)
        $explicitArgs=(!$key -or $d.overrideArgs -ne $false)
        $options=@{}
        if($explicitExe){$options.Executable=$d.executable}
        if($explicitArgs){$options.LaunchArgs=$d.args}
        $p=New-GameProfile -FolderPath $folder -GameName $d.profile -KnownGame $key -Prefix $d.prefix -ForceGeneric:(!$key) @options
        if($p.KnownGame -ne $key){Fail 'Detected game differs from your selection. Check the game or use Custom.'}
        $detected=$p.Executable
        # The shipped SPT template uses the display name "Single Player Tarkov", not its lookup key.
        if($d.id -eq 'spt'){& $manager {param($p,$defaults) _ApplyDefaultProfileValues $p $defaults} $p $templates.spt}
        $p.Executable=if($explicitExe -or $detected -eq 'server.exe'){$d.executable}else{$detected}
        if($p.Executable -ne $d.executable){Assert-EccDesktopServerFiles $folder $p.Executable $key {param($path) LocalPath $path}}
        if($explicitArgs -and $p.LaunchArgs -cne $d.args){
            $p.LaunchArgs=$d.args
            $p.LaunchArgState=Build-LaunchArgState -GameName $key -LaunchArgs $d.args
        }
        $p.ProcessPriority=$priorityNames[$d.priority]
        foreach($field in $policyFields.Keys){$p[$policyFields[$field]]=[int]$d[$field]}
        $p.EnableAutoRestart=$d.auto
        $p.MaxRestartsPerHour=$d.retries
        $p.MaxRamGB=if($d.ram -ne ''){$d.ram}
        if($configRoot){
            $p.ConfigRoot=$configRoot
            $p.ConfigRoots=[string[]]@($configRoot; $p.ConfigRoots | Where-Object {$_ -ne $configRoot})
        }
        if($protocol){$p[$protocol+'Host']=$d.address;$p[$protocol+'Port']=$d.remote}
        $p.EccDesktop=@{argsVisible=($explicitArgs -or $p.LaunchArgs -ceq $d.args)}
        foreach($field in $extras){$p.EccDesktop[$field]=$d[$field]}
        if($key -eq 'Palworld' -and !$explicitArgs){
            Sync-PalworldArguments $p
        }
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
            try{$saved=[Ecc.ConfigFiles]::Save($dir,$Source.Source,$text,$Source.Row.revision,65001,$true,$null)}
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
        $root=LocalPath $p.FolderPath
        if(!(Test-EccLocalEntry $root -Directory)){
            Stop-ProfileRead profile_folder_missing 'Join lookup failed. The SPT server folder is missing. Check the installation in Profiles.'
        }
        $stage='join_config'
        $folders=@(
            if($p.ConfigRoot){LocalPath $p.ConfigRoot}
            if([string]$p.ExePath -match '(^|[\\/])SPT_Runtime[\\/]'){ "$root\SPT_Runtime\SPT_Data\configs" }
            "$root\SPT_Data\configs"
            "$root\SPT_Runtime\SPT_Data\configs"
            $root
            "$root\SPT_Runtime"
            "$root\Aki_Data\configs"
            "$root\SPT_Runtime\Aki_Data\configs"
        )
        foreach($folder in $folders){
            $file=LocalPath "$folder\http.json"
            # Only a missing candidate allows trying another layout. Never
            # silently replace a locked or denied active config with a stale copy.
            if(!(Test-EccLocalEntry $file)){continue}
            $raw=[Ecc.ConfigFiles]::Read($file,$null).Text
            $stage='parse'
            $cfg=ConvertFrom-Json -InputObject $raw -ErrorAction Stop
            if($cfg -isnot [pscustomobject] -or "$($cfg.port)" -notmatch '^[0-9]{1,5}$' -or [int]$cfg.port -lt 1 -or [int]$cfg.port -gt 65535){throw 'port'}
            $bind=([string]$cfg.ip).Trim().Trim('[',']')
            $ip=$null
            if($bind -eq 'localhost' -or ([Net.IPAddress]::TryParse($bind,[ref]$ip) -and [Net.IPAddress]::IsLoopback($ip))){
                return @{port=[int]$cfg.port;ip=$bind;localOnly=$true}
            }
            return @{port=[int]$cfg.port;ip=$bind}
        }
    }catch{
        if($_.Exception.Data['profileReason']){throw}
        if($stage -eq 'parse'){
            Stop-ProfileRead profile_join_config_invalid 'Join lookup failed. Invalid http.json. Check JSON syntax and the game port.'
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
    $port=@{mc=25565;pz=16261;hy=5520;vh=2456;pw=8211;sf=7777;dz=26900;spt=6969}[$row.id]
    $source='Game default (unverified)'
    foreach($value in $p.ServerPort,$p.GamePort,$p.EccDesktop.port){
        if("$value" -match '^\d{1,5}$' -and [int]$value -ge 1 -and [int]$value -le 65535){$port=[int]$value;$source='Profile (unverified)'}
    }
    $join=$p.ServerPassword
    $bind=''
    $external=$p.PublicIP
    $outside=$p.PublicPort
    if($row.id -eq 'spt'){
        $cfg=Read-SptJoinConfig $p
        $status=if($cfg.localOnly){'Local connections only. Review the bind address in http.json before LAN use.'}
            else{'Check the multiplayer mod for player connection details.'}
        return @{status=$status;apiOnly=$true;localOnly=$cfg.localOnly;addresses=@();port=$cfg.port
            source='SPT http.json API only. No player endpoint verified.';publicHost='';publicPort=$null;joinPassword='Unknown'}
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
            $configured=$null
            switch($row.id){
                mc {
                    if($raw -match '(?m)^server-port\s*=\s*(\d+)'){$configured=$Matches[1]}
                    if($raw -match '(?m)^server-ip[ \t]*=([^\r\n]*)'){$bind=$Matches[1].Trim()}
                }
                pz {
                    if($raw -match '(?m)^DefaultPort\s*=\s*(\d+)'){$configured=$Matches[1]}
                    if($raw -match '(?m)^Password[ \t]*=([^\r\n]*)'){$join=$Matches[1]}
                }
                dz {
                    $xml=[xml]::new();$xml.XmlResolver=$null;$xml.LoadXml($raw)
                    $configured=$xml.SelectSingleNode('//property[@name="ServerPort"]').value
                    $join=$xml.SelectSingleNode('//property[@name="ServerPassword"]').value
                }
                pw {
                    if($raw -match '(?:\(|,)\s*ServerPassword\s*=\s*"([^"\r\n]*)"'){$join=$Matches[1]}
                    if($raw -match '(?:\(|,)\s*PublicIP\s*=\s*"([^"]+)"'){$external=$Matches[1]}
                    if($raw -match '(?:\(|,)\s*PublicPort\s*=\s*(\d+)'){$outside=$Matches[1]}
                }
                hy {$cfg=$raw|ConvertFrom-Json;if($cfg.PSObject.Properties['Password']){$join=$cfg.Password}}
            }
            if($configured){$port=$configured;$source='Server config'}
        }
    }catch{
        $configHint=if($configRead){'Game config could not be parsed. Check its syntax in Config Editor.'}
            else{switch(Get-EccLocalFailureKind $_.Exception){
                'missing' {'Game config missing. Verify the saved location after first launch.'}
                'denied' {'Game config access denied. Check read permissions for the account running ECC.'}
                'unsafe' {'Game config path rejected. Select a local folder without links or wildcards.'}
                default {'Game config unreadable. Check file locks and verify the active config.'}
            }}
    }
    $launchSource='Launch options'
    if($row.id -in 'vh','pw','rust' -and $p.Executable -match '\.(bat|cmd)$' -and $p.EccDesktop.launch -ne 'Managed copy'){
        # Only inspect a single literal server command. Never execute a script or expand variables.
        $launch=''
        $join=$port=$outside=$null
        $source='Original script unresolved. Check the actual server command.'
        try{
            $path=[Ecc.ConfigFiles]::PathFor((LocalPath $p.FolderPath),$p.Executable)
            $scriptText=[Ecc.ConfigFiles]::Read($path,$null).Text -replace '[ \t]+\^\r?\n[ \t]*',' '
            $program=@{vh='valheim_server';pw='PalServer';rust='RustDedicated'}[$row.id]
            $commands=[regex]::Matches($scriptText,'(?im)^[ \t]*@?(?:start[ \t]+(?:"[^"]*"[ \t]+)?(?:/[\w]+[ \t]+)*)?"?(?:\.\\)?'+$program+'(?:\.exe)?"?[ \t]+([^\r\n]*)')
            if($commands.Count -eq 1 -and $commands[0].Groups[1].Value -notmatch '[%!^&|<>]'){
                $launch=$commands[0].Groups[1].Value
                $launchSource='Original script (unverified)'
            }
        }catch{ $source='Original script unreadable. Check the launcher path and permissions.' }
    }
    $portOption=if($row.id -eq 'rust'){'\+server\.port'}else{'--?(?:port|server-port)'}
    if($launch -match ('(?:^|\s)'+$portOption+'(?:=|\s+)"?(\d{1,5})"?(?=\s|$)')){$port=$Matches[1];$source=$launchSource}
    if($row.id -eq 'hy' -and $launch -match '(?:^|\s)--bind(?:=|\s+)"?([\d.]+):(\d{1,5})\b'){$bind=$Matches[1];$port=$Matches[2];$source='Launch options'}
    if($row.id -eq 'vh' -and $launch -match '(?:^|\s)-password(?:=|\s+)(?:"([^"]*)"|(\S+))'){$join=$Matches[1]+$Matches[2]}
    if($configHint){$source+=" - $configHint"}
    if("$port" -notmatch '^\d{1,5}$' -or [int]$port -gt 65535 -or [int]$port -lt 1){$port=$null}
    if("$outside" -notmatch '^\d{1,5}$' -or [int]$outside -gt 65535 -or [int]$outside -lt 1){$outside=$port}
    if("$external" -notmatch '^[a-z0-9][a-z0-9.-]{0,252}$' -or $external -in 'localhost','0.0.0.0','127.0.0.1'){$external=''}
    $ips=@(foreach($nic in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()){
        if($nic.OperationalStatus -ne 'Up' -or $nic.NetworkInterfaceType -eq 'Loopback'){continue}
        foreach($u in $nic.GetIPProperties().UnicastAddresses){
            if($u.Address.AddressFamily -eq 'InterNetwork' -and $u.Address.IPAddressToString -notmatch '^(169\.254|127)\.'){$u.Address.IPAddressToString}
        }
    })
    if($bind -and $bind -notin '0.0.0.0','::'){$ips=@($ips|Where-Object {$_ -eq $bind})}
    $password=if($row.id -eq 'mc'){'No native password'}elseif($join -isnot [string]){'Unknown'}elseif(!$join){'None'}else{$join}
    return @{status='Player connection details read';addresses=$ips;port=$port;source=$source;publicHost=$external;publicPort=$outside;joinPassword=$password}
}
function UpdateProfile($request){
    $patch=if($Action -eq 'Update'){$request.changes}else{@{maintenance=$true}}
    if($request.prefix -isnot [string] -or $request.revision -isnot [string] -or $request.id -isnot [string] -or
       $patch -isnot [Collections.IDictionary] -or !$patch.Count){Fail 'Expected a saved profile and edited fields.'}
    $target=@{Prefix=$request.prefix}
    if(![IO.Directory]::Exists($dir)){Fail 'Profile folder missing. Reload profiles.'}
    try{$lock=[IO.File]::Open((Join-Path $dir '.ecc-create.lock'),'OpenOrCreate','ReadWrite','None')}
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
        if(!$row -or $row.id -cne $request.id -or $row.revision -cne $request.revision){
            if($Action -eq 'Join'){Stop-ProfileRead profile_changed 'Join lookup failed. Profile changed or disappeared. Reload profiles before retrying.'}
            if($Action -eq 'Verify'){Stop-ProfileRead profile_changed 'Profile changed or disappeared. Reload profiles before verifying.'}
            Fail 'Profile changed or disappeared. Reload profiles before saving.'
        }
        # An imported profile can name a client even if no launcher field is being edited.
        # Keep Remove and the corrective Update available for a bad selection.
        if($Action -in 'Join','Verify' -or ($Action -in 'Launcher','Credentials' -and $request.mode -in 'apply','rescan')){
            $saved=$target.Profile
            if($saved.FolderPath -and $saved.Executable){
                try{Assert-EccDesktopServerFiles (LocalPath $saved.FolderPath) $saved.Executable $saved.KnownGame {param($path) LocalPath $path}}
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
            return @{ok=$true;profile=$row;detail=(Get-PlayerJoinInfo $target.Profile $row)}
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
                $removeName=$target.Source
                $removeHash=$row.revision
                Assert-ProfileDetached -Prefix $row.prefix -Commit { [void][Ecc.ConfigFiles]::Remove($removeFolder,$removeName,$removeHash,$null) }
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
        if($Action -in 'Launcher','Credentials'){
            if($Action -ne 'Credentials' -or $request.mode -ne 'inspect'){Assert-DesktopRestPolicy $p}
            . "$PSScriptRoot\LocalGuards.ps1"
            if($Action -eq 'Launcher'){
                if($request.mode -cnotin 'inspect','apply','restore'){Fail 'Unknown launcher operation.'}
                . "$PSScriptRoot\ManagedLauncher.ps1"
                $detail=Invoke-DesktopLauncher -Profile $p -Operation $request.mode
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
                    if($Action -eq 'Credentials' -and $detail.fileReady -and $request.mode -eq 'apply'){
                        Fail 'Server config saved but profile save could not be confirmed. Reload profiles and use Rescan & import.'
                    }
                    throw
                }
            }
            return @{ok=$true;profile=$row;detail=$detail}
        }
        if($p.EccDesktop.managedLauncher -and ($patch.ContainsKey('directory') -or $patch.ContainsKey('executable') -or ($patch.ContainsKey('launch') -and $patch.launch -ne 'Managed copy'))){
            Fail 'Restore the vendor launcher before changing the source or folder.'
        }
        $numbers=$limits.Clone()
        $numbers.ram=512
        $numbers.minRam=512
        $numbers.remote=65535
        foreach($field in $patch.Keys){
            $value=$patch[$field]
            if($field -cin $editableAdvanced){
                Set-AdvancedField $p $row $field $value
            }elseif($field -cin $flags){
                if($value -isnot [bool]){Fail 'Invalid profile switch.'}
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
            $p.LaunchArgs=$patch.args
            $p.LaunchArgState=Build-LaunchArgState -GameName $games[$row.id] -LaunchArgs $patch.args
            $p.EccDesktop.argsVisible=$true
        }
        if($patch.ContainsKey('priority')){
            if(!$priorityNames.ContainsKey($patch.priority)){Fail 'Invalid priority.'}
            $p.ProcessPriority=$priorityNames[$patch.priority]
        }
        if($patch.ContainsKey('launch') -and $patch.launch -notin 'Managed copy','Original','Manual'){Fail 'Invalid launcher mode.'}
        if($patch.ContainsKey('ram')){$p.MaxRamGB=if($patch.ram -ne ''){$patch.ram}}
        if($patch.ContainsKey('minRam')){$p.MinRamGB=if($patch.minRam -ne ''){$patch.minRam}}
        if(($patch.ContainsKey('minRam') -or $patch.ContainsKey('ram')) -and $p.MaxRamGB -and $p.MinRamGB -gt $p.MaxRamGB){Fail 'Minimum RAM exceeds maximum RAM.'}
        foreach($field in $policyFields.Keys){
            if($patch.ContainsKey($field)){$p[$policyFields[$field]]=[int]$patch[$field]}
        }
        if($patch.ContainsKey('auto')){$p.EnableAutoRestart=$patch.auto}
        if($patch.ContainsKey('retries')){$p.MaxRestartsPerHour=$patch.retries}
        foreach($field in $extras){
            if($patch.ContainsKey($field)){$p.EccDesktop[$field]=$patch[$field]}
        }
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
        CheckLauncher {
            $d=ConvertTo-Hashtable -Object ([Console]::In.ReadToEnd()|ConvertFrom-Json)
            if($d.id -isnot [string] -or !$games.Contains($d.id) -or $d.executable -isnot [string] -or $d.directory -isnot [string]){Fail 'Check the game, server folder and launch file.'}
            $folder=LocalPath $d.directory
            if(![IO.Directory]::Exists($folder) -or $folder.Length -le 3){Fail 'Choose an existing local server folder.'}
            Assert-EccDesktopServerFiles $folder $d.executable $games[$d.id] {param($path) LocalPath $path}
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
