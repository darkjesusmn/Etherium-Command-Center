function Refuse([string]$message){throw [IO.InvalidDataException]::new($message)}

# The list worker and the profile writer derive exactly the same opaque keys
# from the current saved revision. No launch argument is accepted from the UI.
function Get-EccAscendedModSelection($Profile,[string]$Revision){
    $line=$Profile.LaunchArgs
    if($Profile.EditionId -cne 'asa' -or [IO.Path]::GetFileName($Profile.Executable) -ine 'ArkAscendedServer.exe' -or
       $Profile.EccDesktop.managedLauncher -or $Profile.EccDesktop.launch -eq 'Manual' -or
       $line -isnot [string] -or $line.Length -gt 4096 -or $line -match '["''\x00-\x1f|<>;&%]' -or
       $Revision -notmatch '^[A-F0-9]{64}\z'){
        Refuse 'Select a direct Ascended server EXE with unambiguous, unquoted arguments before changing the mod list.'
    }
    $tokens=[regex]::Matches($line,'(?i)(?<!\S)(-mods=)([1-9][0-9]{0,17}(?:,[1-9][0-9]{0,17})*)(?=\s|$)')
    if($tokens.Count -gt 1 -or [regex]::Matches($line,'(?i)(?:-mods\b|(?:^|[\s?-])(?:activeMods|gameModIds|mods)\s*=)').Count -ne $tokens.Count){
        Refuse 'Use one -mods argument with comma-separated numeric CurseForge IDs and no spaces.'
    }
    $enabled=@{}
    $order=@()
    $slot=0
    $length=0
    $flag='-mods='
    if($tokens.Count){
        $token=$tokens[0]
        $flag=$token.Groups[1].Value
        $slot=$token.Index
        $length=$token.Length
        $order=$token.Groups[2].Value.Split(',')
        foreach($id in $order){
            if($enabled.ContainsKey($id)){Refuse 'Repeated Ascended mod ID. Check the saved launcher.'}
            $enabled[$id]=$true
        }
    }
    $prior=$Profile.EccDesktop.ascendedMods
    if($null -ne $prior){
        if($prior -isnot [Collections.IDictionary] -or $prior.order -isnot [array] -or
           $prior.slot -isnot [int] -and $prior.slot -isnot [long] -or $prior.slot -lt 0 -or $prior.slot -gt $line.Length -or
           $prior.flag -isnot [string] -or $prior.flag -ine '-mods=' -or
           ($tokens.Count -and ($prior.slot -ne $slot -or $prior.flag -cne $flag)) -or
           (!$tokens.Count -and (($prior.slot -and $line[$prior.slot-1] -ne ' ') -or ($prior.slot -lt $line.Length -and $line[$prior.slot] -ne ' ')))){
            Refuse 'Ascended mod recovery data differs from the launcher. Review the profile and backup.'
        }
        $slot=[int]$prior.slot
        $flag=$prior.flag
        $expected=Get-EccAscendedStamp $line $prior.order $slot $flag
        if($prior.stamp -cne $expected -or (($prior.order | Where-Object {$enabled.ContainsKey($_)}) -join ',') -cne ($order -join ',')){
            Refuse 'Ascended launch options changed outside the mod editor. Review the saved launcher and backup.'
        }
        $order=$prior.order
    }
    if($order.Count -gt 1024){Refuse 'Too many Ascended mod IDs.'}
    $items=[Collections.Generic.List[object]]::new()
    $lookup=@{}
    foreach($id in $order){
        if($id -isnot [string] -or $id -cnotmatch '^[1-9][0-9]{0,17}\z'){Refuse 'Invalid Ascended mod ID.'}
        $key=[Ecc.ConfigFiles]::Hash([Text.Encoding]::UTF8.GetBytes("asa|$Revision|$id"))
        if($lookup.ContainsKey($key)){Refuse 'Repeated Ascended mod ID.'}
        $lookup[$key]=$id
        $active=$enabled.ContainsKey($id)
        $items.Add(@{name="CurseForge $id";category='Mod ID';group='Ascended';key=$key;size=$null;managed=$true
            status=if($active){'Enabled'}else{'Disabled'}
            canAdopt=$false;canRemove=$false;canRestore=$false;canEnable=!$active;canDisable=$active})
    }
    return @{order=$order;enabled=$enabled;slot=$slot;length=$length;flag=$flag;items=$items.ToArray();lookup=$lookup}
}
function Get-EccAscendedStamp($Line,$Order,$Slot,$Flag){
    [Ecc.ConfigFiles]::Hash([Text.Encoding]::UTF8.GetBytes("$Slot|$Flag|$($Order -join ',')|$Line"))
}
function Set-EccAscendedModSelection($Profile,[string]$Revision,$Change){
    if($Change -isnot [Collections.IDictionary] -or $Change.Count -ne 3 -or $Change.confirmed -isnot [bool] -or !$Change.confirmed -or
       $Change.op -isnot [string] -or $Change.op -cnotin 'Enable','Disable' -or
       $Change['keys'] -isnot [array] -or $Change['keys'].Count -lt 1 -or $Change['keys'].Count -gt 512){
        Refuse 'Confirm a selection of existing Ascended mods before changing the launcher.'
    }
    $plan=Get-EccAscendedModSelection $Profile $Revision
    $enable=$Change.op -eq 'Enable'
    foreach($key in $Change['keys']){
        if($key -isnot [string] -or $key -cnotmatch '^[A-F0-9]{64}\z' -or !$plan.lookup.ContainsKey($key)){
            Refuse 'Ascended mod selection changed. Refresh before saving.'
        }
        $id=$plan.lookup[$key]
        if($plan.enabled.ContainsKey($id) -eq $enable){Refuse 'Repeated or stale Ascended selection.'}
        if($enable){$plan.enabled[$id]=$true}else{$plan.enabled.Remove($id)}
    }
    $list=($plan.order|Where-Object {$plan.enabled.ContainsKey($_)}) -join ','
    $token=if($list){$plan.flag+$list}else{''}
    $line=$Profile.LaunchArgs.Remove($plan.slot,$plan.length).Insert($plan.slot,$token)
    $Profile.LaunchArgs=$line
    if($plan.enabled.Count -eq $plan.order.Count){$Profile.EccDesktop.Remove('ascendedMods')}
    else{
        $Profile.EccDesktop.ascendedMods=@{order=$plan.order;slot=$plan.slot;flag=$plan.flag
            stamp=Get-EccAscendedStamp $line $plan.order $plan.slot $plan.flag}
    }
}

# File.Exists and Directory.Exists both return false for denied access. During a
# requested Verify or Join this can send someone to regenerate an existing file.
# Check attributes only after LocalPath has rejected remote and linked paths.
# Discovery still uses its cheap, best-effort checks for optional candidates.
function Test-EccLocalEntry([string]$Path,[switch]$Directory){
    try{
        $attributes=[IO.File]::GetAttributes($Path)
        if($attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Select a local path without links or junctions.'}
        if([bool]($attributes -band [IO.FileAttributes]::Directory) -ne $Directory.IsPresent){
            throw [IO.IOException]::new('Wrong local entry type.')
        }
        return $true
    }catch{
        if((Get-EccLocalFailureKind $_.Exception) -eq 'missing'){return $false}
        throw
    }
}

# PowerShell wraps exceptions from .NET calls. Classify their cause without
# reading the message, which can contain an absolute path or a config value.
function Get-EccLocalFailureKind([Exception]$Exception){
    $cause=$Exception.GetBaseException()
    if($cause -is [UnauthorizedAccessException] -or $cause -is [Security.SecurityException]){return 'denied'}
    if($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){return 'missing'}
    if($cause -is [IO.InvalidDataException] -or $cause -is [ArgumentException] -or
       $cause -is [NotSupportedException] -or $cause -is [IO.PathTooLongException]){return 'unsafe'}
    return 'unreadable'
}
function Get-EccJavaEntry([string]$Path,[string]$Source,[string]$Root,[switch]$Directory,[switch]$Runtime){
    $result=@{source=$Source;path='';issue=''}
    try{
        $automatic=$Source -in 'PATH','JAVA_HOME'
        $file=LocalPath $Path -DiscoveryCandidate:$automatic
        if(!$file){$result.issue='unsafe';return $result}
        # Match Assert-EccDesktopServerFiles after resolving working directories
        # and -jar arguments, neither of which is in its Executable field.
        $parent=if($Directory){$file}else{[IO.Path]::GetDirectoryName($file)}
        $inactive='(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)(?:[\\/]|$)'
        if((!$Runtime -and $parent -match $inactive) -or
           ($Root -and !$file.StartsWith($Root.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase) -and $file -ine $Root) -or
           ($Runtime -and [IO.Path]::GetFileName($file) -ine 'java.exe')){
            $result.issue='unsafe'
        }elseif(!(Test-EccLocalEntry $file -Directory:$Directory)){
            $result.issue='missing'
        }elseif(!$Directory){
            $stream=[IO.File]::Open($file,'Open','Read','ReadWrite')
            try{if(!$stream.Length){$result.issue='unreadable'}}finally{$stream.Dispose()}
        }
        if(!$result.issue){$result.path=$file}
    }catch{$result.issue=Get-EccLocalFailureKind $_.Exception}
    return $result
}
function Get-EccAutomaticJava {
    # A path entry must stand on its own. Never resolve against the working
    # directory, an unselected bundled runtime or an executable alias.
    foreach($source in 'PATH','JAVA_HOME'){
        $entries=if($source -eq 'PATH'){[string]$env:PATH -split ';'}else{[string]$env:JAVA_HOME}
        foreach($entry in $entries){
            if([string]::IsNullOrWhiteSpace($entry)){continue}
            try{
                $folder=$entry.Trim()
                if($folder -match '^"([^"]+)"\z'){$folder=$Matches[1]}
                $folder=[Environment]::ExpandEnvironmentVariables($folder)
                if($folder -notmatch '^[a-z]:[\\/]' -or $folder -match '[";]|%[^%]+%'){continue}
                $leaf=if($source -eq 'PATH'){'java.exe'}else{'bin\java.exe'}
                $path=LocalPath ([IO.Path]::Combine($folder,$leaf)) -DiscoveryCandidate
                if($path -and [IO.File]::Exists($path)){
                    $java=Get-EccJavaEntry $path $source -Runtime
                    if(!$java.issue){return $java}
                }
            }catch{continue}
        }
    }
}
function Get-EccLaunchJava($Profile){
    $saved=$Profile.DesktopJavaPath
    if($null -eq $saved -or ($saved -is [string] -and $saved.Length -eq 0)){return Get-EccAutomaticJava}
    if($saved -isnot [string]){return @{source='selected';path='';issue='unsafe'}}
    return Get-EccJavaEntry $saved selected -Runtime
}
function Get-EccJavaWorkingDirectory($Profile){
    try{
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        if($folder.Length -le 3){return @{source='folder';path='';issue='unsafe'}}
        $setting=[string]$Profile.WorkingDirectory
        if([string]::IsNullOrWhiteSpace($setting)){return Get-EccJavaEntry $folder folder -Directory}
        $work=[IO.Path]::Combine($folder,[Environment]::ExpandEnvironmentVariables($setting))
        return Get-EccJavaEntry $work working $folder -Directory
    }catch{return @{source='working';path='';issue=(Get-EccLocalFailureKind $_.Exception)}}
}
function Get-EccJavaFile($Profile,[string]$Option){
    # ServerManager prepends -jar and optional --assets only for a JAR
    # executable. A bare java/java.exe uses the literal argument list.
    $direct=$Profile.Executable -match '\.jar$'
    $jar=$Option -ceq '-jar'
    $source='argument'
    $selected=$null
    try{
        if($jar -and $direct){
            $source='executable'
            $selected=[string]$Profile.Executable
        }elseif(!$jar -and $direct -and ![string]::IsNullOrWhiteSpace($Profile.AssetFile)){
            $source='asset'
            $selected=[string]$Profile.AssetFile
        }
        # Treat quoted groups as one token, including --assets="a b".
        # Never match a switch inside a quoted JVM property or path.
        $text=([string]$Profile.LaunchArgs).Trim()
        $end=0
        $pending=$false
        foreach($token in [regex]::Matches($text,'\G\s*((?:[^\s"]|"[^"]*")+)(?=\s|\z)')){
            $end=$token.Index+$token.Length
            $value=$token.Groups[1].Value.Replace('"','')
            if($pending){
                $selected=$value
                $pending=$false
            }elseif($value -ieq $Option -or $value.StartsWith($Option+'=',[StringComparison]::OrdinalIgnoreCase)){
                if($null -ne $selected -or ($jar -and $value -cne '-jar') -or !$value.StartsWith($Option,[StringComparison]::Ordinal)){throw [ArgumentException]::new()}
                if($value.Length -eq $Option.Length){$pending=$true}else{$selected=$value.Substring($Option.Length+1)}
            }
        }
        if($pending -or $end -ne $text.Length){throw [ArgumentException]::new()}
        if($null -eq $selected){
            if($jar){
                if(!$text){throw [ArgumentException]::new()}
                return
            }
            $source='default'
            $selected='Assets.zip'
        }
        if([string]::IsNullOrWhiteSpace($selected) -or ($jar -and $selected -notmatch '\.jar\z')){throw [ArgumentException]::new()}
        $work=Get-EccJavaWorkingDirectory $Profile
        if($work.issue){return $work}
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        return Get-EccJavaEntry ([IO.Path]::Combine($work.path,$selected)) $source $folder
    }catch{return @{source=$source;path='';issue=(Get-EccLocalFailureKind $_.Exception)}}
}
function Get-EccLaunchJar($Profile){Get-EccJavaFile $Profile '-jar'}
function Get-EccHytaleAssets($Profile){Get-EccJavaFile $Profile '--assets'}
function Assert-EccLaunchJava($profile){
    if($profile.Executable -notin 'java','java.exe' -and $profile.Executable -notmatch '\.jar$'){return}
    $java=Get-EccLaunchJava $profile
    if(!$java){Refuse 'ECC found no usable java.exe on PATH or under JAVA_HOME. Select a compatible java.exe in Launcher or restart ECC after changing the environment.'}
    if($java.issue){Refuse 'Check the selected java.exe in Launcher, or clear it to use PATH or JAVA_HOME. Run Verify again.'}
    $work=Get-EccJavaWorkingDirectory $profile
    if($work.issue){Refuse 'Select an existing working directory inside the server folder and run Verify again.'}
    $jar=Get-EccLaunchJar $profile
    if($jar -and $jar.issue){Refuse 'Check the Java entry point. Select a readable JAR inside the server folder or supply the Java main class and run Verify again.'}
    if($profile.KnownGame -eq 'Hytale'){
        $assets=Get-EccHytaleAssets $profile
        if($assets.issue){Refuse 'Check the Hytale assets file. Use one readable assets path inside the server folder and run Verify again.'}
    }
    $profile.DesktopJavaPath=$java.path
}
function LocalPath([string]$path,[switch]$DiscoveryCandidate){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($path -notmatch '^[a-z]:[\\/]' -or $path.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($path.Substring(0,1)).DriveType -ne 'Fixed'){
        if($DiscoveryCandidate){return}
        Refuse 'Server Control requires a local fixed drive.'
    }
    $full=[IO.Path]::GetFullPath($path)
    $part=$full.Substring(0,3)
    foreach($segment in $full.Substring(3).Split('\')){
        if(!$segment){continue}
        $part=[IO.Path]::Combine($part,$segment)
        if(([IO.Directory]::Exists($part) -or [IO.File]::Exists($part)) -and
            ([IO.File]::GetAttributes($part) -band [IO.FileAttributes]::ReparsePoint)){
            if($DiscoveryCandidate){return}
            Refuse 'Select a local path without links or junctions.'
        }
    }
    return $full

    }catch{
        # A rejected optional PATH entry is not a failed operator selection.
        # Still count and time it, just like the explicit skips above.
        if($DiscoveryCandidate){return}
        $eccFailed=$_
        throw
    }
    finally{
        if($script:eccWork){Complete-EccSpan 'LocalPath' $eccSpan $eccFailed}
    }
}

# The exception to portable storage covers final downloads only. Never trust
# a destination supplied with a download request or remember a previous root.
function Assert-EccDownloadFolder {
    param([string]$Root,[string]$Path)
    if($Path -eq ''){return ''}
    function RejectFolder([string]$reason){throw [IO.InvalidDataException]::new($reason)}
    function ProtectFolder([string]$other){
        if(!$other){return}
        $other=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($other)).TrimEnd('\')
        if(($full+'\').StartsWith($other+'\',[StringComparison]::OrdinalIgnoreCase) -or
           ($other+'\').StartsWith($full+'\',[StringComparison]::OrdinalIgnoreCase)){
            RejectFolder 'Keep downloads separate from ECC, game servers and saved settings.'
        }
    }
    try{
        if($Path -notmatch '^[a-z]:[\\/]' -or $Path.Substring(2) -match '[:*?"<>|\x00-\x1f~%]|[. ]([\\/]|$)' -or
           [IO.DriveInfo]::new($Path.Substring(0,1)).DriveType -ne 'Fixed'){
            RejectFolder 'Choose an existing folder on a local fixed drive, without shortcuts or relative paths.'
        }
        $full=[IO.Path]::GetFullPath($Path).TrimEnd('\')
        if($full.Length -le 3){RejectFolder 'Select a dedicated folder instead of a drive root.'}
        ProtectFolder $Root
        for($d=[IO.DirectoryInfo]::new($full);$d.Parent;$d=$d.Parent){
            if(!$d.Exists -or ($d.Attributes -band 1024)){RejectFolder 'Reconnect the download drive or select an existing folder without links or junctions.'}
            foreach($marker in 'server.properties','server.jar','bedrock_server.exe','HytaleServer.jar','Server\HytaleServer.jar','SPT.Server.exe','EscapeFromTarkov.exe','StartServer64.bat','ProjectZomboidServer.bat','FactoryServer.exe','7DaysToDieServer.exe','TerrariaServer.exe','RustDedicated.exe','ShooterGame\Binaries\Win64','PalServer.exe','valheim_server.exe'){
                if([IO.File]::Exists("$d\$marker") -or [IO.Directory]::Exists("$d\$marker")){RejectFolder 'Select a download folder outside game installations.'}
            }
        }
        foreach($name in 'Mods','Servers'){
            foreach($item in [IO.DirectoryInfo]::new($full).EnumerateFileSystemInfos($name)){
              if($item -isnot [IO.DirectoryInfo] -or ($item.Attributes -band 1024)){
                RejectFolder 'Downloads require ordinary Mods and Servers directories without links.'
              }
            }
        }
        $profiles=[IO.DirectoryInfo]::new("$Root\Profiles")
        if($profiles.Exists){
            if($profiles.Attributes -band 1024){RejectFolder 'Resolve linked profiles before choosing a download folder.'}
            foreach($file in $profiles.EnumerateFiles('*.json')){
                if($file.Attributes -band 1024){RejectFolder 'Resolve linked profiles before choosing a download folder.'}
                $row=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($file.FullName)) -ErrorAction Stop
                $base=[Environment]::ExpandEnvironmentVariables([string]$row.FolderPath)
                if($base -notmatch '^[a-z]:[\\/]'){RejectFolder 'Check saved server folders before choosing a download folder.'}
                ProtectFolder $base
                foreach($dir in @($row.ConfigRoot)+@($row.ConfigRoots)+@($row.SaveRoot)){
                    if($dir){ProtectFolder ([IO.Path]::Combine($base,[Environment]::ExpandEnvironmentVariables($dir)))}
                }
                if($row.EccDesktop.config){
                    ProtectFolder ([IO.Path]::GetDirectoryName([IO.Path]::Combine($base,[Environment]::ExpandEnvironmentVariables($row.EccDesktop.config))))
                }
                if($row.KnownGame -eq 'SPT' -and [IO.Path]::GetFileName($base.TrimEnd('\')) -in 'SPT','SPT_Runtime'){
                    $client=[IO.Path]::GetDirectoryName($base.TrimEnd('\'))
                    if([IO.File]::Exists("$client\EscapeFromTarkov.exe")){ProtectFolder $client}
                }
                if($row.KnownGame -eq 'ProjectZomboid'){
                    if($row.LaunchArgs -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
                        ProtectFolder ([IO.Path]::Combine($base,($Matches[1]+$Matches[2])))
                    }else{ProtectFolder "$env:USERPROFILE\Zomboid"}
                }
            }
        }
        return $full
    }catch [IO.InvalidDataException]{throw}
    catch{RejectFolder 'Check access to the download folder and saved profiles. No download location was substituted.'}
}

function Assert-EccDisabledFolder {
    param([string]$Root,[string]$Path,[string]$Previous)
    # Reuse the fixed-volume, profile, game-marker and ancestor checks.
    function CheckedLocation([string]$value){
        try{return Assert-EccDownloadFolder -Root $Root -Path $value}
        catch{throw [IO.InvalidDataException]::new('Choose an existing local Disabled mods folder outside ECC, game installations and saved data. Reconnect any missing drive.')}
    }
    $next=CheckedLocation $Path
    if($next -eq $Previous){return $next}
    if($Previous){
        $old=CheckedLocation $Previous
        $pending=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
        $pending.Push([IO.DirectoryInfo]::new($old))
        $count=0
        while($pending.Count){
            $current=$pending.Pop()
            foreach($entry in $current.EnumerateFileSystemInfos()){
                $count++
                if($entry -isnot [IO.DirectoryInfo] -or ($entry.Attributes -band 1024) -or $count -gt 10000){
                    throw [IO.InvalidDataException]::new('Enable stored mods and review any remaining files before changing the Disabled mods folder.')
                }
                $pending.Push($entry)
            }
        }
    }
    if($next -and [IO.DirectoryInfo]::new($next).GetFileSystemInfos().Length){
        throw [IO.InvalidDataException]::new('Choose an empty folder dedicated to disabled mods.')
    }
    return $next
}

function Save-EccDownload {
    param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][ValidateSet('Mods','Servers')][string]$Kind,
          [Parameter(Mandatory)][string]$SourcePath,[Parameter(Mandatory)][string]$Leaf,[string]$ExpectedHash)
    $directory=Get-EccDownloadFolder -Root $Root -Kind $Kind
    if(!$directory){return}
    if($Leaf -notmatch '\A[a-z0-9][a-z0-9_.-]{0,140}\.(jar|zip)\z' -or $Leaf -match '^(con|prn|aux|nul|com\d|lpt\d)\.' -or
       ($ExpectedHash -and $ExpectedHash -notmatch '\A[a-f0-9]{64}\z')){
        throw [IO.InvalidDataException]::new('Check the download name and verification details.')
    }
    $source=[IO.Path]::GetFullPath($SourcePath)
    $prefix=[IO.Path]::GetFullPath($Root).TrimEnd('\')+'\'
    if(!$source.StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase)){throw [IO.InvalidDataException]::new('Only verified ECC downloads can be saved here.')}
    $path=[IO.Path]::Combine($directory,$Leaf)
    $hasher=[Security.Cryptography.SHA256]::Create()
    $reader=$writer=$null
    $created=$complete=$false
    try{
        for($part=[IO.FileInfo]::new($source);$part -and $part.FullName.Length -ge $prefix.Length;){
            if($part.Attributes -band 1024){throw 'Linked source'}
            if($part -is [IO.FileInfo]){$part=$part.Directory}else{$part=$part.Parent}
        }
        $reader=[IO.File]::Open($source,'Open','Read','Read')
        $digest=[BitConverter]::ToString($hasher.ComputeHash($reader)).Replace('-','')
        if(!$reader.Length -or ($ExpectedHash -and $ExpectedHash -ne $digest)){throw 'Changed download'}
        if([IO.File]::Exists($path)){
            if([IO.File]::GetAttributes($path) -band 1024){throw 'Linked destination'}
            $writer=[IO.File]::Open($path,'Open','Read','Read')
        }else{
            $writer=[IO.File]::Open($path,'CreateNew','ReadWrite','None')
            $created=$true
            $reader.Position=0
            $reader.CopyTo($writer)
            $writer.Flush($true)
            $writer.Position=0
        }
        if([BitConverter]::ToString($hasher.ComputeHash($writer)).Replace('-','') -ne $digest){
            throw [IO.InvalidDataException]::new('A different file already uses this download name. Keep it and choose a separate download folder.')
        }
        $complete=$true
        return $path
    }catch [IO.InvalidDataException]{throw}
    catch{throw [IO.InvalidDataException]::new('Could not save the verified download. Check folder access and free space.')}
    finally{
        if($reader){$reader.Dispose()}
        if($writer){$writer.Dispose()}
        $hasher.Dispose()
        if($created -and !$complete){[IO.File]::Delete($path)}
    }
}

function Get-EccDownloadFolder {
    param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][ValidateSet('Mods','Servers')][string]$Kind,[switch]$ReadOnly)
    $settings="$Root\Config\Settings.json"
    try{
        if(([IO.File]::GetAttributes("$Root\Config") -band 1024) -or ([IO.File]::GetAttributes($settings) -band 1040)){
            throw 'Invalid settings location'
        }
        $config=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($settings)) -ErrorAction Stop
        if($config -isnot [pscustomobject]){throw 'Invalid settings'}
        if(!$config.PSObject.Properties['DesktopDownloadFolder']){return}
        if($config.DesktopDownloadFolder -isnot [string]){throw 'Invalid folder'}
    }catch [IO.DirectoryNotFoundException]{return}
    catch [IO.FileNotFoundException]{return}
    catch{throw [IO.InvalidDataException]::new('Check the saved Downloads settings before downloading.')}
    $folder=Assert-EccDownloadFolder -Root $Root -Path $config.DesktopDownloadFolder
    if(!$folder){return}
    $target=[IO.Path]::Combine($folder,$Kind)
    if($ReadOnly){return $target}
    try{
        $created=[IO.Directory]::CreateDirectory($target)
        if($created.Attributes -band 1024){throw 'Linked destination'}
        $null=Assert-EccDownloadFolder -Root $Root -Path $folder
        return $target
    }catch{throw [IO.InvalidDataException]::new('The selected download location is unavailable. Check the drive and folder permissions.')}
}
