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
