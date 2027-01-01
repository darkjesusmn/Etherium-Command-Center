# Worker-owned history. Callers select an ID, never a backup path or digest.
# The history and its local integrity key travel with ECC. Both are private
# application data, outside all provider, game and staging directories.
function Get-EccModStore([string]$EccRoot,[string]$Prefix,[string]$Revision){
    if($Prefix -notmatch '\A[A-Z0-9_-]{1,32}\z' -or $Revision -notmatch '\A[a-f0-9]{64}\z'){Refuse 'Refresh the saved profile.'}
    $null=Resolve-EccModRelativePath $Prefix
    $base=(LocalPath $EccRoot).TrimEnd('\')
    if($base.Length -lt 4 -or ![IO.Directory]::Exists($base)){Refuse 'Invalid ECC data root.'}
    LocalPath "$base\Requirements\GameWork\Mods\$Prefix"
}

# Existing recovery files stay where their owner put them. New authenticated
# history imports only the old index rows. Never rewrite or move old payloads.
function Get-EccLegacyModStore([string]$Store){
    if($Store -match '\A(.+)\\Requirements\\GameWork\\Mods\\([A-Z0-9_-]{1,32})\z'){
        return LocalPath "$($Matches[1])\Backups\Mods\$($Matches[2])"
    }
}
function Get-EccModReceiptFolder([string]$Store,[string]$Id){
    if($Id -cnotmatch '\A[0-9a-f]{32}\z'){Refuse 'Invalid mod history identifier.'}
    $folder=LocalPath "$Store\$Id"
    if(![IO.Directory]::Exists($folder)){
        $old=Get-EccLegacyModStore $Store
        if($old){return LocalPath "$old\$Id"}
    }
    return $folder
}

function Get-EccModScope([string]$EccRoot,[string]$GameRoot){
    $base=(LocalPath $EccRoot).TrimEnd('\')+'\'
    $game=(LocalPath $GameRoot).TrimEnd('\')
    $identity=if($game.StartsWith($base,[StringComparison]::OrdinalIgnoreCase)){'portable/'+$game.Substring($base.Length)}else{'external/'+$game}
    $hash=[Security.Cryptography.SHA256]::Create()
    try{[BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($identity.ToUpperInvariant()))).Replace('-','')}
    finally{$hash.Dispose()}
}

function Get-EccLocalModVault([string]$EccRoot,[string]$GameRoot){
    $scope=Get-EccModScope $EccRoot $GameRoot
    # Use a short folder key for Win32 path limits. Each record is still
    # checked against the full scope and prefix before it can be used.
    LocalPath "$EccRoot\Requirements\GameWork\LocalMods\$($scope.Substring(0,16))"
}

function Read-EccModBytes([string]$Path,[int]$Limit){
    $reader=[IO.File]::OpenRead((LocalPath $Path))
    try{
        [Ecc.ModStageIO]::EnsureRegular($reader)
        if(!$reader.Length -or $reader.Length -gt $Limit){Refuse 'The mod history record has an invalid size.'}
        $buffer=[byte[]]::new($reader.Length)
        $n=0
        while($n -lt $buffer.Length){
            $part=$reader.Read($buffer,$n,$buffer.Length-$n)
            if(!$part){Refuse 'The mod history record is incomplete.'}
            $n+=$part
        }
        return ,$buffer
    }finally{$reader.Dispose()}
}

function Write-EccModBytes([string]$Path,[byte[]]$Bytes,[switch]$Replace){
    $target=LocalPath $Path
    $temp=LocalPath "$target.$([guid]::NewGuid().ToString('N')).tmp"
    $writer=[IO.File]::Open($temp,'CreateNew','Write','None')
    try{
        try{$writer.Write($Bytes,0,$Bytes.Length);$writer.Flush($true)}finally{$writer.Dispose()}
        if($Replace){
            [IO.File]::Replace($temp,$target,[System.Management.Automation.Language.NullString]::Value)
        }else{[IO.File]::Move($temp,$target)}
    }finally{if([IO.File]::Exists($temp)){[IO.File]::Delete((LocalPath $temp))}}
}

function Read-EccModIndex([string]$Store){
    $path=LocalPath "$Store\history.dat"
    $key=LocalPath "$Store\history.key"
    $index=@{Path=$path;KeyPath=$key;Rows=[Collections.Generic.List[object]]::new();Key=$null}
    if(![IO.File]::Exists($path) -and ![IO.File]::Exists($key)){
        $old=Get-EccLegacyModStore $Store
        if($old -and [IO.Directory]::Exists($old)){$index.Rows=(Read-EccModIndex $old).Rows}
        return $index
    }
    if(![IO.File]::Exists($path) -or ![IO.File]::Exists($key)){Refuse 'Mod history is incomplete. Recover the history and key together.'}
    $index.Key=Read-EccModBytes $key 32
    $bytes=Read-EccModBytes $path 16MB
    if($index.Key.Length -ne 32 -or $bytes.Length -le 32){Refuse 'Invalid mod history.'}
    $mac=[Security.Cryptography.HMACSHA256]::new($index.Key)
    try{
        $tag=$mac.ComputeHash($bytes,32,$bytes.Length-32)
        if([BitConverter]::ToString($tag) -cne [BitConverter]::ToString($bytes,0,32)){Refuse 'Mod history verification failed. No files were changed.'}
    }finally{$mac.Dispose()}
    $data=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes,32,$bytes.Length-32))
    if($data.Version -ne 1 -or $null -eq $data.Rows){Refuse 'Unsupported mod history.'}
    foreach($row in $data.Rows){$index.Rows.Add($row)}
    return $index
}

# New detached packs and disabled units live in the portable installation.
# A legacy pack is an existing server. Never create a fresh one at its old path.
function Get-EccDetachedPack($EccRoot,$GameRoot,$PackId){
    if($PackId -notmatch '\A[1-9][0-9]{0,18}\z'){Refuse 'Select a verified pack project.'}
    if(((LocalPath $EccRoot).TrimEnd('\')+'\').StartsWith(((LocalPath $GameRoot).TrimEnd('\')+'\'),[StringComparison]::OrdinalIgnoreCase)){
        Refuse 'ECC cannot be located inside the destination.'
    }
    $scope=(Get-EccModScope $EccRoot $GameRoot).Substring(0,16)
    $portable=LocalPath "$EccRoot\Servers\$scope\ECC-ServerPacks\$PackId"
    $legacy=LocalPath "$GameRoot\ECC-ServerPacks\$PackId"
    if([IO.Directory]::Exists($legacy) -or [IO.File]::Exists($legacy)){
        if([IO.Directory]::Exists($portable) -or [IO.File]::Exists($portable)){Refuse 'Two server pack folders exist. Resolve the duplicate before continuing.'}
        return $legacy
    }
    return $portable
}
function Get-EccDisabledLibrary($EccRoot,$GameRoot){
    if([IO.Path]::GetPathRoot($EccRoot) -eq [IO.Path]::GetPathRoot($GameRoot)){return}
    $settings=[IO.Path]::GetFullPath("$EccRoot\Config\Settings.json")
    # Hold the settings writer mutex through the worker's final rename and index update.
    if(!$script:disabledSettingsMutex){
        $hash=[Security.Cryptography.SHA256]::Create()
        try{$name='Local\EccSettings'+[BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($settings.ToUpperInvariant())))}
        finally{$hash.Dispose()}
        $mutex=[Threading.Mutex]::new($false,$name)
        try{$held=$mutex.WaitOne(5000)}catch [Threading.AbandonedMutexException]{$held=$true}
        if(!$held){$mutex.Dispose();Refuse 'Settings are busy. Refresh the mod list and try again.'}
        $script:disabledSettingsMutex=$mutex
    }
    try{
        if(([IO.File]::GetAttributes("$EccRoot\Config") -band 1024) -or ([IO.File]::GetAttributes($settings) -band 1040)){throw 'Unsafe settings'}
        $config=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($settings)) -ErrorAction Stop
        if($config -isnot [pscustomobject]){throw 'Invalid settings'}
    }catch [IO.DirectoryNotFoundException]{return}
    catch [IO.FileNotFoundException]{return}
    catch{Refuse 'Check the saved Disabled mods settings.'}
    if(!$config.PSObject.Properties['DesktopDisabledFolder']){return}
    $path=$config.DesktopDisabledFolder
    if($path -isnot [string]){Refuse 'Check the Disabled mods folder.'}
    if(!$path -or [IO.Path]::GetPathRoot($path) -ne [IO.Path]::GetPathRoot($GameRoot)){return}
    . "$PSScriptRoot\LocalGuards.ps1"
    $library=Assert-EccDisabledFolder -Root $EccRoot -Path $path -Previous $path
    foreach($protected in $GameRoot,$config.DesktopDownloadFolder){
        if(!$protected){continue}
        $other=[IO.Path]::GetFullPath($protected).TrimEnd('\')+'\'
        if(($library+'\').StartsWith($other,[StringComparison]::OrdinalIgnoreCase) -or $other.StartsWith($library+'\',[StringComparison]::OrdinalIgnoreCase)){
            Refuse 'Keep disabled mods outside game and download folders.'
        }
    }
    LocalPath $library
}
function Get-EccSptDisabled($EccRoot,$GameRoot,$Kind){
    if($Kind -notin 'SptServer','SptClient'){Refuse 'Unsupported SPT location.'}
    $scope=(Get-EccModScope $EccRoot $GameRoot).Substring(0,16)
    $library=Get-EccDisabledLibrary $EccRoot $GameRoot
    if($library){return LocalPath "$library\SPT\$scope\$Kind"}
    LocalPath "$EccRoot\Requirements\GameWork\DisabledMods\$scope\$Kind"
}

# Existing local mods keep their original destinations even when disabled or
# removed files live in a recovery folder. Inspect every profile sharing the
# installation. A different prefix must not appear to free the same filename.
function Get-EccLocalModClaims([string]$EccRoot,[string]$GameRoot,[string]$Kind,[string]$PackId){
    $base=(LocalPath $GameRoot).TrimEnd('\')
    $roots=@($base)
    # A separate project folder can itself have a second saved profile.
    if($Kind -in 'HytalePack','MinecraftPack' -and $PackId -cmatch '\A[1-9][0-9]{0,18}\z'){
        $roots+=Get-EccDetachedPack $EccRoot $base $PackId
    }
    if($Kind -eq 'SptServer' -and [IO.Path]::GetFileName($base) -in 'SPT','SPT_Runtime'){
        $roots+=[IO.Path]::GetDirectoryName($base)
    }
    if($Kind -in 'Hytale','HytalePack' -and [IO.Path]::GetFileName($base) -eq 'Server' -and
       [IO.File]::Exists((LocalPath "$base\HytaleServer.jar"))){
        $roots+=[IO.Path]::GetDirectoryName($base)
    }
    $claims=@{}
    $count=0
    $bytes=0L
    foreach($dir in $roots){
        $scope=Get-EccModScope $EccRoot $dir
        $localVault=Get-EccLocalModVault $EccRoot $dir
        $legacy=LocalPath "$dir\ECC-Local-Mods"
        $stores=foreach($vault in $localVault,$legacy){
            if([IO.Directory]::Exists($vault)){[IO.Directory]::EnumerateDirectories($vault)}
        }
        foreach($path in $stores){
            $prefix=[IO.Path]::GetFileName($path)
            if($prefix -notmatch '\A[A-Z0-9_-]{1,32}\z'){continue}
            $store=LocalPath $path
            $index=LocalPath "$store\history.dat"
            if([IO.File]::Exists($index)){$bytes+=[IO.FileInfo]::new($index).Length}
            if(++$count -gt 128 -or $bytes -gt 32MB){Refuse 'Too much local mod recovery history to verify safely.'}
            $history=Read-EccModIndex $store
            foreach($record in $history.Rows){
                if($record.scope -cne $scope -or $record.prefix -ne $prefix -or $record.leaf -match '[\\/]' -or
                   (Resolve-EccModRelativePath $record.leaf) -cne $record.leaf -or
                   ($record.relativeRoot -cne 'Pal\Content\Paks\~mods' -and (Resolve-EccModRelativePath $record.relativeRoot) -cne $record.relativeRoot)){
                    Refuse 'The local mod recovery history does not match this installation. Review Existing mods.'
                }
                $claims["$dir\$($record.relativeRoot)\$($record.leaf)"]=$true
            }
        }
    }
    return $claims
}

function Assert-EccModDestination($Claims,[string]$Root,[string]$Relative){
    if(!$Claims.Count){return}
    $path=$Root
    foreach($part in $Relative.Split('\')){
        $path+="\$part"
        if($Claims.ContainsKey($path)){Refuse 'This destination belongs to a local mod. Review Existing mods before changing it.'}
    }
}

function Save-EccModIndex($Index){
    $json=ConvertTo-Json -InputObject @{Version=1;Rows=$Index.Rows.ToArray()} -Depth 8 -Compress
    $bytes=[Text.Encoding]::UTF8.GetBytes($json)
    if($bytes.Length+32 -gt 16MB){Refuse 'Mod history is full. Review existing receipts before archiving history.'}
    $replace=$null -ne $Index.Key
    if(!$replace){
        $Index.Key=[byte[]]::new(32)
        $rng=[Security.Cryptography.RandomNumberGenerator]::Create()
        try{$rng.GetBytes($Index.Key)}finally{$rng.Dispose()}
        Write-EccModBytes $Index.KeyPath $Index.Key
    }
    $mac=[Security.Cryptography.HMACSHA256]::new($Index.Key)
    try{
        $encoded=[byte[]]::new(32+$bytes.Length)
        $mac.ComputeHash($bytes).CopyTo($encoded,0)
        $bytes.CopyTo($encoded,32)
        try{Write-EccModBytes $Index.Path $encoded -Replace:$replace}
        catch{
            # No game mutation can begin before the first durable record. Do
            # not strand a newly created key after a failed first publication.
            if(!$replace -and ![IO.File]::Exists($Index.Path)){
                [IO.File]::Delete((LocalPath $Index.KeyPath))
            }
            throw
        }
    }finally{$mac.Dispose()}
}

function Get-EccModHistory {
    param([string]$EccRoot,[string]$GameRoot,[string]$Prefix,[string]$Revision,[string]$Kind,[scriptblock]$Trace)
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $historyLock=$null
    try{
        Write-EccModEvent $Trace DEBUG 'Checking saved mod history and interrupted operations.'
        $store=Get-EccModStore $EccRoot $Prefix $Revision
        $scope=Get-EccModScope $EccRoot $GameRoot
        if([IO.Directory]::Exists($store)){
            $historyLock=[IO.File]::Open((LocalPath "$store\.lock"),'OpenOrCreate','ReadWrite','None')
            [Ecc.ModStageIO]::EnsureRegular($historyLock)
        }
        $index=Read-EccModIndex $store
        $blocked=$false
        foreach($item in $index.Rows){if($item.Status -eq 'Interrupted'){$blocked=$true;break}}
        for($n=$index.Rows.Count-1;$n -ge 0;$n--){
            $item=$index.Rows[$n]
            if($item.Scope -ne $scope -or ($Kind -and $Kind -ne $item.Kind)){continue}
            [pscustomobject]@{
                Id=$item.Id;ReceiptHash=$item.ReceiptHash;Kind=$item.Kind;PackId=$item.PackId
                CreatedUtc=$item.CreatedUtc;Files=$item.Files;Packages=$item.Packages;Status=$item.Status
                NoRestore=[bool]$item.NoRestore
                CanRestore=(!$item.NoRestore -and ($item.Status -eq 'Interrupted' -or (!$blocked -and $item.Status -eq 'Installed')))
                RestartRequired=($item.Status -in 'Installed','Interrupted')
            }
        }
        Write-EccModEvent $Trace CONTEXT 'Read verified mod history for this game installation.'
        $failed=$false
    }catch{
        $failed=$_
        Write-EccModEvent $Trace ERROR 'Mod history could not be verified or is in use.'
        if($_.Exception -is [IO.InvalidDataException]){throw}
        Refuse 'Mod history is busy or inaccessible. Check permissions and try again.'
    }finally{
        if($historyLock){$historyLock.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Get-EccModHistory' $watch $failed}
        Write-EccModEvent $Trace PERF 'Get-EccModHistory' $watch.Elapsed.TotalMilliseconds
    }
}

# Only files from the last verified install in this project folder can be
# replaced. An update receipt includes every managed mod, including unchanged
# ones. Removal rows have no After value and confer no future ownership.
function Get-EccHytalePackMods($Store,$Receipt,$PackId,$Scope){
    $projectId=$PackId -creplace '^active-',''
    if(!$Receipt -or $Receipt.Id -cnotmatch '\A[a-f0-9]{32}\z' -or
       $Receipt.Kind -ne 'HytalePack' -or $Receipt.Status -ne 'Installed' -or $Receipt.PackId -cne $PackId -or
       $Receipt.Packages.Count -ne 1 -or $Receipt.Packages[0].ProjectId -cne $projectId){
        Refuse 'No verified Hytale pack installation for this folder. Check Downloads before updating.'
    }
    $bytes=Read-EccModBytes "$(Get-EccModReceiptFolder $Store $Receipt.Id)\receipt.json" 16MB
    $hash=[Security.Cryptography.SHA256]::Create()
    try{$digest=[BitConverter]::ToString($hash.ComputeHash($bytes)).Replace('-','')}finally{$hash.Dispose()}
    if($digest -ne $Receipt.ReceiptHash){Refuse 'Hytale pack recovery record changed. Check Downloads before updating.'}
    $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes))
    if($record.Id -cne $Receipt.Id -or $record.Kind -ne 'HytalePack' -or $record.PackId -cne $PackId -or
       $record.Scope -ne $Scope -or $record.Files.Count -ne $Receipt.Files -or $record.Packages.Count -ne 1 -or
       $record.Packages[0].ProjectId -cne $projectId -or $record.Packages[0].FileId -cne $Receipt.Packages[0].FileId){
        Refuse 'Hytale pack history does not match this project.'
    }
    $mods=@{}
    foreach($item in $record.Files){
        if(!$item.After -or $item.Path -notmatch '^mods\\[^\\]+\.(jar|zip)\z'){continue}
        $path=Assert-EccModFile HytalePack $item.Path -ActivePack
        if($item.After -notmatch '\A[a-f0-9]{64}\z' -or $mods.ContainsKey($path)){Refuse 'Invalid Hytale pack file record.'}
        $mods[$path]=$item.After
    }
    if(!$mods.Count){Refuse 'No managed JAR or ZIP files directly in this Hytale pack mods folder. Follow the publisher update instructions.'}
    return $mods
}

function Get-EccModPackageRecord($Package,[string]$Kind){
    if(!$Package.ProjectId -and !$Package.FileId){return}
    if($Package.ProjectId -notmatch '\A[1-9][0-9]{0,18}\z' -or $Package.FileId -notmatch '\A[1-9][0-9]{0,18}\z' -or
       ([string]$Package.Name).Length -gt 256 -or [string]$Package.Name -match '[\x00-\x1f]' -or $Package.Required.Count -gt 512){
        Refuse 'Invalid verified mod package metadata.'
    }
    $required=[Collections.Generic.List[string]]::new()
    foreach($dependency in $Package.Required){
        if([string]$dependency -notmatch '\A[1-9][0-9]{0,18}\z'){Refuse 'Invalid verified mod dependency.'}
        $required.Add([string]$dependency)
    }
    $result=@{ProjectId=[string]$Package.ProjectId;FileId=[string]$Package.FileId;Name=[string]$Package.Name
        Required=$required.ToArray();Path='';Sha256=''}
    if($Kind -eq 'MinecraftPack' -and $Package.PackVersion){
        if($Package.PackVersion -isnot [string] -or $Package.PackVersion.Length -gt 200 -or $Package.PackVersion -match '[\p{Cc}\p{Cf}]'){Refuse 'Invalid pack release label.'}
        $result.PackVersion=$Package.PackVersion
    }
    if($Kind -in 'Minecraft','Hytale'){
        if($Package.Files.Count -ne 1){Refuse 'Expected one file per managed mod.'}
        $result.Path=Assert-EccModFile $Kind $Package.Files[0].RelativePath
        $result.Sha256=$Package.Files[0].Sha256
        if($Kind -eq 'Minecraft'){$result.State='Enabled'}
    }
    $result
}

# Resolve the current package again under the transaction lock. An earlier
# inventory, a matching filename or an old receipt cannot authorize a change.
function Get-EccMinecraftPackageIndex($History,[string]$Scope){
    $current=@{}
    foreach($row in $History.Rows){
        if($row.Kind -ne 'Minecraft' -or $row.Scope -ne $Scope -or $row.Status -ne 'Installed'){continue}
        foreach($package in $row.Packages){
            $current[[string]$package.ProjectId]=@{Package=$package;Id=$row.Id}
        }
    }
    $current
}

function Assert-EccMinecraftDependencies($Current,$Package,[string]$Destination,[bool]$Enable){
    if(!$Enable){
        foreach($other in $Current.Values){
            $dependent=$other.Package
            if($dependent.ProjectId -ne $Package.ProjectId -and $dependent.State -notin 'Disabled','Removed' -and
               $dependent.Required -contains $Package.ProjectId){
                Refuse 'Another enabled Minecraft mod requires this mod. Disable its dependents first.'
            }
        }
        return
    }
    $seen=@{}
    $pending=[Collections.Generic.Stack[object]]::new()
    $pending.Push($Package)
    while($pending.Count){
        $parent=$pending.Pop()
        foreach($id in $parent.Required){
            if($seen[$id]){continue}
            $seen[$id]=$true
            $required=$Current[$id].Package
            if(!$required -or $required.State -in 'Disabled','Removed' -or $required.ProjectId -eq $Package.ProjectId){
                Refuse 'Enable all required Minecraft mods before enabling this mod.'
            }
            $name=Assert-EccModFile Minecraft $required.Path
            $path=LocalPath "$Destination\$name"
            $off=LocalPath "$path.disabled"
            if(![IO.File]::Exists($path) -or [IO.File]::Exists($off) -or [IO.Directory]::Exists($off) -or
               (Get-EccModHash $path) -ne $required.Sha256){
                Refuse 'A required Minecraft mod is missing, changed or disabled. Refresh the inventory.'
            }
            $pending.Push($required)
        }
    }
}

function Resolve-EccMinecraftChange($Current,$Requested,[string]$Action,[string]$Destination){
    $package=$Current[[string]$Requested.ProjectId].Package
    $state=if($package.State){$package.State}else{'Enabled'}
    if(!$package -or $state -cnotin 'Enabled','Disabled' -or $package.Sha256 -notmatch '\A[a-f0-9]{64}\z' -or
       $package.FileId -cne [string]$Requested.FileId -or $package.Path -cne [string]$Requested.Path -or
       $package.Sha256 -ne [string]$Requested.Sha256 -or $package.Name -cne [string]$Requested.Name -or
       ($package.Required -join ',') -cne ($Requested.Required -join ',') -or ($Requested.State -and $Requested.State -cne $state)){
        Refuse 'This Minecraft package is no longer current. Refresh the managed inventory.'
    }
    if(($Action -ceq 'Enable' -and $state -ne 'Disabled') -or ($Action -ceq 'Disable' -and $state -ne 'Enabled')){
        Refuse 'The Minecraft mod is already in the selected state.'
    }
    $name=Assert-EccModFile Minecraft $package.Path
    $from=if($state -eq 'Enabled'){$name}else{"$name.disabled"}
    $to=if($state -eq 'Enabled'){"$name.disabled"}else{$name}
    $source=LocalPath "$Destination\$from"
    $other=LocalPath "$Destination\$to"
    if(![IO.File]::Exists($source) -or (Get-EccModHash $source) -ne $package.Sha256){
        Refuse 'The managed Minecraft JAR is missing or changed. Refresh the inventory.'
    }
    if([IO.File]::Exists($other) -or [IO.Directory]::Exists($other)){
        Refuse 'The other Minecraft mod path is occupied. Existing files will be kept.'
    }
    Assert-EccMinecraftDependencies $Current $package $Destination ($Action -eq 'Enable')
    $next=switch($Action){Enable {'Enabled'} Disable {'Disabled'} Uninstall {'Removed'}}
    @{From=$from;To=$to;Record=@{ProjectId=$package.ProjectId;FileId=$package.FileId;Required=$package.Required
        Name=$package.Name;Path=$name;Sha256=$package.Sha256;State=$next}}
}
